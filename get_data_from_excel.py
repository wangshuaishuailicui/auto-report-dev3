# -*- coding: utf-8 -*-
"""
天佑国事 合众为一
自由 民主 平等
wss
"""
import pandas as pd
import screenshot_1
import screenshot_2
import screenshot_3
import screenshot_4
import screenshot_5
import screenshot_6
import screenshot_7
import get_send_mail
import get_send_mail_test
import openpyxl
import sys
"""
该代码的作用是两个，
第一是做数据验证，验证数据结构符不符合之前的预定
第二是做数据分析，包括获取需要的单元格值和截图。
"""

def data_checking_1():
    file_path = "./analyze_data/data.xlsx"
    cell_text_mapping = {
        "E2": "总销售额",
        "F2": "总销售额同比",
        "G2": "会员总销售额",
        "H2": "会员总销售额同比",
        "P2": "有效招新人数",
        "R2": "有效招新人数同比",
        "S2": "新会员人数",
        "T2": "新会员人数同比",
        "U2": "新会员总销售额",
        "V2": "新会员总销售额同比",
        "AC2": "老会员人数",
        "AD2": "老会员人数同比",
        "AE2": "老会员总销售额",
        "AF2": "老会员总销售额同比",
        "D13": "线下",
        "D19": "线上",
        "D20": "全渠道"
    }

    try:
        # 打开Excel文件（只读模式，提升效率）
        workbook = openpyxl.load_workbook(file_path, read_only=True)
        # 关键修改：指定读取名为「会员运营指标_MTD」的工作表
        worksheet = workbook["会员运营指标_MTD"]

        # 遍历每个需要核对的单元格
        for cell_pos, target_text in cell_text_mapping.items():
            # 获取单元格的原始值，并去除首尾空格（避免因空格导致的误判）
            cell_value = worksheet[cell_pos].value
            if cell_value is None:
                cell_value = ""  # 空单元格转为空字符串
            actual_text = str(cell_value).strip()

            # 核对文本是否一致
            if actual_text != target_text:
                print(f"错误：单元格{cell_pos}内容不匹配")
                print(f"  预期：{target_text}")
                print(f"  实际：{actual_text}")
                return 2

        # 所有单元格文本都匹配
        return 1

    except FileNotFoundError:
        print(f"错误：未找到文件 {file_path}")
        return 2
    except KeyError:
        print(f"错误：Excel文件中未找到名为「会员运营指标_MTD」的工作表")
        return 2
    except Exception as e:
        print(f"读取/核对Excel时发生错误：{str(e)}")
        return 2
    finally:
        # 确保关闭工作簿，释放资源
        if 'workbook' in locals():
            workbook.close()

def data_checking_2():
    file_path = "./analyze_data/data.xlsx"
    cell_text_mapping = {
        "E2": "消费人数",
        "F2": "消费人数同比",
        "G2": "销售额",
        "H2": "销售额同比",
        "S2": "消费人数",
        "T2": "消费人数同比",
        "U2": "销售额",
        "V2": "销售额同比",

        "AG2": "消费人数",
        "AH2": "消费人数同比",
        "AI2": "销售额",
        "AJ2": "销售额同比",

        "AU2": "消费人数",
        "AV2": "消费人数同比",
        "AW2": "销售额",
        "AX2": "销售额同比",

        "BI2": "消费人数",
        "BJ2": "消费人数同比",
        "BK2": "销售额",
        "BL2": "销售额同比",

        "D13": "线下",
        "D18": "线上",
        "D19": "全渠道"
    }

    try:
        # 打开Excel文件（只读模式，提升效率）
        workbook = openpyxl.load_workbook(file_path, read_only=True)
        # 关键修改：指定读取名为「会员运营指标_MTD」的工作表
        worksheet = workbook["耀黑钻分析_MTD"]

        # 遍历每个需要核对的单元格
        for cell_pos, target_text in cell_text_mapping.items():
            # 获取单元格的原始值，并去除首尾空格（避免因空格导致的误判）
            cell_value = worksheet[cell_pos].value
            if cell_value is None:
                cell_value = ""  # 空单元格转为空字符串
            actual_text = str(cell_value).strip()

            # 核对文本是否一致
            if actual_text != target_text:
                print(f"错误：单元格{cell_pos}内容不匹配")
                print(f"  预期：{target_text}")
                print(f"  实际：{actual_text}")
                return 2

        # 所有单元格文本都匹配
        return 1

    except FileNotFoundError:
        print(f"错误：未找到文件 {file_path}")
        return 2
    except KeyError:
        print(f"错误：Excel文件中未找到名为「会员运营指标_MTD」的工作表")
        return 2
    except Exception as e:
        print(f"读取/核对Excel时发生错误：{str(e)}")
        return 2
    finally:
        # 确保关闭工作簿，释放资源
        if 'workbook' in locals():
            workbook.close()



def data_analyse():
    try:
        excel_file_path = "./analyze_data/data.xlsx"  # Excel文件路径
        sheet_name_1 = "会员运营指标_MTD"  # 工作表名称
        sheet_name_2 = "耀黑钻分析_MTD"  # 工作表名称
        screenshot_putout_1= "./screenshot/总计数据.png"  # 截图保存路径
        screenshot_putout_2 = "./screenshot/新老会员.png"  # 截图保存路径
        screenshot_putout_3 = "./screenshot/TTL耀黑钻卡.png"  # 截图保存路径
        screenshot_putout_4 = "./screenshot/耀黑卡.png"  # 截图保存路径
        screenshot_putout_5 = "./screenshot/黑卡.png"  # 截图保存路径
        screenshot_putout_6 = "./screenshot/钻卡.png"  # 截图保存路径
        screenshot_putout_7 = "./screenshot/金卡.png"  # 截图保存路径

        # 第一步，做数据验证


        #第一部分
        try:
            gmv_num_total_offline_e13, gmv_num_total_ratio_offline_f13, gmv_num_member_offline_g13, gmv_num_member_ratio_offline_h13, gmv_num_total_online_e19, gmv_num_total_ratio_online_f19, gmv_num_member_online_g19, gmv_num_member_ratio_online_h19, region_list_gmv_total_offline, region_list_gmv_total_online = screenshot_1.screenshot_value_1(excel_file_path , sheet_name_1 , screenshot_putout_1)
        except:
            print('在第一模块取数截图出错，程序停止')
            sys.exit(0)


        #第二部分
        try:
            gmv_new_member_offline_u13, gmv_new_member_offline_ratio_v13, gmv_old_member_offline_ae13, gmv_old_member_offline_ratio_af13, gmv_new_member_online_u19, gmv_new_member_online_ratio_v19, gmv_old_member_online_ae19, gmv_old_member_online_ratio_af19, user_new_offline_p13, user_new_offline_ratio_r13, user_old_offline_ac13, user_old_offline_ratio_ad13, user_new_online_p19, user_new_online_ratio_r19, user_old_online_ac19, user_old_online_ratio_ad19, region_list_gmv_new_member_offline, region_list_gmv_old_member_offline, region_list_user_new_offline, region_list_user_old_offline = screenshot_2.screenshot_value_2(excel_file_path, sheet_name_1, screenshot_putout_2)
        except:
            print('在第二模块取数截图出错，程序停止')
            sys.exit(0)

        #第三部分
        try:
            gmv_ttl_offline_red_list, gmv_ttl_online_red_list, num_user_offline_e13, num_user_offline_ratio_f13, num_gmv_offline_g13, num_gmv_offline_ratio_h13, num_avg_spend_offline_ratio_j13, num_user_online_e19, num_user_online_ratio_f19, num_gmv_online_g19, num_gmv_online_ratio_h19, num_avg_spend_online_ratio_j19 = screenshot_3.screenshot_value_3(
                excel_file_path, sheet_name_2, screenshot_putout_3)
        except:
            print('在第三模块取数截图出错，程序停止')
            sys.exit(0)

        #第四部分
        try:
            user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online = screenshot_4.screenshot_value_4(excel_file_path, sheet_name_2, screenshot_putout_4)
        except:
            print('在第四模块取数截图出错，程序停止')
            sys.exit(0)

        #第五部分
        try:
          user_num_black_offline_ag13, user_num_black_ratio_offline_ah13, gmv_num_black_offline_ai13, gmv_num_black_ratio_offline_aj13, gmv_avg_spend_black_ratio_offline_al13, user_num_black_online_ag19, user_num_black_ratio_online_ah19, gmv_num_black_online_ai19, gmv_num_black_ratio_online_aj19, gmv_avg_spend_black_ratio_offline_al19, region_list_gmv_black_offline, region_list_gmv_black_online = screenshot_5.screenshot_value_5(
            excel_file_path, sheet_name_2, screenshot_putout_5)
        except:
            print('在第五模块取数截图出错，程序停止')
            sys.exit(0)

        #第六部分
        try:
            user_num_diamond_offline_au13, user_num_diamond_ratio_offline_av13, gmv_num_diamond_offline_aw13, gmv_num_diamond_ratio_offline_ax13, gmv_avg_spend_diamond_ratio_offline_az13, user_num_diamond_online_au19, user_num_diamond_ratio_online_av19, gmv_num_diamond_online_aw19, gmv_num_diamond_ratio_online_ax19, gmv_avg_spend_diamond_ratio_offline_az19, region_list_gmv_diamond_offline, region_list_gmv_diamond_online = screenshot_6.screenshot_value_6(
                excel_file_path, sheet_name_2, screenshot_putout_6)
        except:
            print('在第六模块取数截图出错，程序停止')
            sys.exit(0)

        #第七部分
        try:
            user_num_gold_offline_bi13, user_num_gold_ratio_offline_bj13, gmv_num_gold_offline_bk13, gmv_num_gold_ratio_offline_bl13, gmv_avg_spend_gold_offline_bm13, gmv_avg_spend_gold_ratio_offline_bn13, user_num_gold_online_bi19, user_num_gold_ratio_online_bj19, gmv_num_gold_online_bk19, gmv_num_gold_ratio_online_bl19, gmv_avg_spend_gold_online_bm19, gmv_avg_spend_gold_ratio_online_bn19 = screenshot_7.screenshot_value_7(
            excel_file_path, sheet_name_2, screenshot_putout_7)
        except:
            print('在第七模块取数截图出错，程序停止')
            sys.exit(0)

        data = {
            'part1': {
                'gmv_num_total_offline_e14': gmv_num_total_offline_e13,
                'gmv_num_total_ratio_offline_f14': gmv_num_total_ratio_offline_f13,
                'gmv_num_member_offline_g14': gmv_num_member_offline_g13,
                'gmv_num_member_ratio_offline_h14': gmv_num_member_ratio_offline_h13,
                'gmv_num_total_online_e20': gmv_num_total_online_e19,
                'gmv_num_total_ratio_online_f20': gmv_num_total_ratio_online_f19,
                'gmv_num_member_online_g20': gmv_num_member_online_g19,
                'gmv_num_member_ratio_online_h20': gmv_num_member_ratio_online_h19,
                'region_list_gmv_total_offline': region_list_gmv_total_offline,
                'region_list_gmv_total_online': region_list_gmv_total_online,
                'image_path': screenshot_putout_1
            },
            'part2': {
                'gmv_new_member_offline_u14': gmv_new_member_offline_u13,
                'gmv_new_member_offline_ratio_v14': gmv_new_member_offline_ratio_v13,
                'gmv_old_member_offline_ae14': gmv_old_member_offline_ae13,
                'gmv_old_member_offline_ratio_af14': gmv_old_member_offline_ratio_af13,
                'gmv_new_member_online_u20': gmv_new_member_online_u19,
                'gmv_new_member_online_ratio_v20': gmv_new_member_online_ratio_v19,
                'gmv_old_member_online_ae20': gmv_old_member_online_ae19,
                'gmv_old_member_online_ratio_af20': gmv_old_member_online_ratio_af19,
                'user_new_offline_p14': user_new_offline_p13,
                'user_new_offline_ratio_r14': user_new_offline_ratio_r13,
                'user_old_offline_ac14': user_old_offline_ac13,
                'user_old_offline_ratio_ad14': user_old_offline_ratio_ad13,
                'user_new_online_p20': user_new_online_p19,
                'user_new_online_ratio_r20': user_new_online_ratio_r19,
                'user_old_online_ac20': user_old_online_ac19,
                'user_old_online_ratio_ad20': user_old_online_ratio_ad19,
                'region_list_gmv_new_member_offline': region_list_gmv_new_member_offline,
                'region_list_gmv_old_member_offline': region_list_gmv_old_member_offline,
                'region_list_user_new_offline': region_list_user_new_offline,
                'region_list_user_old_offline': region_list_user_old_offline,
                'image_path': screenshot_putout_2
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
                'image_path': screenshot_putout_3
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
                'image_path': screenshot_putout_4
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
                'image_path': screenshot_putout_5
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
                'image_path': screenshot_putout_6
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
                'image_path': screenshot_putout_7
            }
        }
        return data
    except:
        print('在取数和截图环境出现问题，导致程序只能停止')
        sys.exit(0)

def data_from_excel():
    result_mark_1 = data_checking_1()
    if result_mark_1 == 1:
        print('会员运营指标_MTD,数据验证没有问题')
    else :
        print('会员运营指标_MTD,数据验证有问题，整个流程被迫停止')
        sys.exit(0)


    result_mark_2 = data_checking_2()
    if result_mark_2 == 1:
        print('耀黑钻分析_MTD,数据验证没有问题')
    else:
        print('耀黑钻分析_MTD,数据验证有问题，整个流程被迫停止')
        sys.exit(0)

    if result_mark_1 == 1 and result_mark_2 == 1:
        print("数据验证都没有问题，可以进入单元格值获取和截图流程")
    else:
        print("数据验证有问题，数据分析流程停止")
        sys.exit(0)

    data = data_analyse()

    return data





# if __name__ == '__main__':
#     excel_file_path = "./analyze_data/data.xlsx"  # Excel文件路径
#     sheet_name_1 = "会员运营指标_MTD"  # 工作表名称
#     sheet_name_2 = "耀黑钻分析_MTD"  # 工作表名称
#     screenshot_putout_1= "./screenshot/总计数据.png"  # 截图保存路径
#     screenshot_putout_2 = "./screenshot/新老会员.png"  # 截图保存路径
#     screenshot_putout_3 = "./screenshot/TTL耀黑钻卡.png"  # 截图保存路径
#     screenshot_putout_4 = "./screenshot/耀黑卡.png"  # 截图保存路径
#     screenshot_putout_5 = "./screenshot/黑卡.png"  # 截图保存路径
#     screenshot_putout_6 = "./screenshot/钻卡.png"  # 截图保存路径
#     screenshot_putout_7 = "./screenshot/金卡.png"  # 截图保存路径
#
#     # 第一步，做数据验证
#
#
#     #第一部分
#     gmv_num_total_offline_e14, gmv_num_total_ratio_offline_f14, gmv_num_member_offline_g14, gmv_num_member_ratio_offline_h14, gmv_num_total_online_e20, gmv_num_total_ratio_online_f20, gmv_num_member_online_g20, gmv_num_member_ratio_online_h20, region_list_gmv_total_offline, region_list_gmv_total_online = screenshot_1.screenshot_value_1(excel_file_path , sheet_name_1 , screenshot_putout_1)
#
#     #第二部分
#     gmv_new_member_offline_u14, gmv_new_member_offline_ratio_v14, gmv_old_member_offline_ae14, gmv_old_member_offline_ratio_af14, gmv_new_member_online_u20, gmv_new_member_online_ratio_v20, gmv_old_member_online_ae20, gmv_old_member_online_ratio_af20, user_new_offline_p14, user_new_offline_ratio_r14, user_old_offline_ac14, user_old_offline_ratio_ad14, user_new_online_p20, user_new_online_ratio_r20, user_old_online_ac20, user_old_online_ratio_ad20, region_list_gmv_new_member_offline, region_list_gmv_old_member_offline, region_list_user_new_offline, region_list_user_old_offline = screenshot_2.screenshot_value_2(excel_file_path, sheet_name_1, screenshot_putout_2)
#
#     #第三部分
#     gmv_ttl_offline_red_list, gmv_ttl_online_red_list, num_user_offline_e13, num_user_offline_ratio_f13, num_gmv_offline_g13, num_gmv_offline_ratio_h13, num_avg_spend_offline_ratio_j13, num_user_online_e19, num_user_online_ratio_f19, num_gmv_online_g19, num_gmv_online_ratio_h19, num_avg_spend_online_ratio_j19 = screenshot_3.screenshot_value_3(
#         excel_file_path, sheet_name_2, screenshot_putout_3)
#
#     #第四部分
#     user_num_shine_offline_s13, user_num_shine_ratio_offline_t13,gmv_num_shine_offline_u13, gmv_num_shine_ratio_offline_v13,gmv_avg_speed_shine_ratio_offline_x13, user_num_shine_online_s19,user_num_shine_ratio_online_t19, gmv_num_shine_online_u19,gmv_num_shine_ratio_online_v19, region_list_gmv_shine_offline,region_list_gmv_shine_online = screenshot_4.screenshot_value_4(excel_file_path, sheet_name_2, screenshot_putout_4)
#
#     #第五部分
#     user_num_black_offline_ag13, user_num_black_ratio_offline_ah13, gmv_num_black_offline_ai13, gmv_num_black_ratio_offline_aj13, gmv_avg_spend_black_ratio_offline_al13, user_num_black_online_ag19, user_num_black_ratio_online_ah19, gmv_num_black_online_ai19, gmv_num_black_ratio_online_aj19, gmv_avg_spend_black_ratio_offline_al19, region_list_gmv_black_offline, region_list_gmv_black_online = screenshot_5.screenshot_value_5(
#         excel_file_path, sheet_name_2, screenshot_putout_5)
#
#     #第六部分
#     user_num_diamond_offline_au13, user_num_diamond_ratio_offline_av13, gmv_num_diamond_offline_aw13, gmv_num_diamond_ratio_offline_ax13, gmv_avg_spend_diamond_ratio_offline_az13, user_num_diamond_online_au19, user_num_diamond_ratio_online_av19, gmv_num_diamond_online_aw19, gmv_num_diamond_ratio_online_ax19, gmv_avg_spend_diamond_ratio_offline_az19, region_list_gmv_diamond_offline, region_list_gmv_diamond_online = screenshot_6.screenshot_value_6(
#         excel_file_path, sheet_name_2, screenshot_putout_6)
#
#     #第七部分
#     user_num_gold_offline_bi13, user_num_gold_ratio_offline_bj13, gmv_num_gold_offline_bk13, gmv_num_gold_ratio_offline_bl13, gmv_avg_spend_gold_offline_bm13, gmv_avg_spend_gold_ratio_offline_bn13, user_num_gold_online_bi19, user_num_gold_ratio_online_bj19, gmv_num_gold_online_bk19, gmv_num_gold_ratio_online_bl19, gmv_avg_spend_gold_online_bm19, gmv_avg_spend_gold_ratio_online_bn19 = screenshot_7.screenshot_value_7(
#         excel_file_path, sheet_name_2, screenshot_putout_7)
#
#     data = {
#         'part1': {
#             'gmv_num_total_offline_e14': gmv_num_total_offline_e14,
#             'gmv_num_total_ratio_offline_f14': gmv_num_total_ratio_offline_f14,
#             'gmv_num_member_offline_g14': gmv_num_member_offline_g14,
#             'gmv_num_member_ratio_offline_h14': gmv_num_member_ratio_offline_h14,
#             'gmv_num_total_online_e20': gmv_num_total_online_e20,
#             'gmv_num_total_ratio_online_f20': gmv_num_total_ratio_online_f20,
#             'gmv_num_member_online_g20': gmv_num_member_online_g20,
#             'gmv_num_member_ratio_online_h20': gmv_num_member_ratio_online_h20,
#             'region_list_gmv_total_offline': region_list_gmv_total_offline,
#             'region_list_gmv_total_online': region_list_gmv_total_online,
#             'image_path': screenshot_putout_1
#         },
#         'part2': {
#             'gmv_new_member_offline_u14': gmv_new_member_offline_u14,
#             'gmv_new_member_offline_ratio_v14': gmv_new_member_offline_ratio_v14,
#             'gmv_old_member_offline_ae14': gmv_old_member_offline_ae14,
#             'gmv_old_member_offline_ratio_af14': gmv_old_member_offline_ratio_af14,
#             'gmv_new_member_online_u20': gmv_new_member_online_u20,
#             'gmv_new_member_online_ratio_v20': gmv_new_member_online_ratio_v20,
#             'gmv_old_member_online_ae20': gmv_old_member_online_ae20,
#             'gmv_old_member_online_ratio_af20': gmv_old_member_online_ratio_af20,
#             'user_new_offline_p14': user_new_offline_p14,
#             'user_new_offline_ratio_r14': user_new_offline_ratio_r14,
#             'user_old_offline_ac14': user_old_offline_ac14,
#             'user_old_offline_ratio_ad14': user_old_offline_ratio_ad14,
#             'user_new_online_p20': user_new_online_p20,
#             'user_new_online_ratio_r20': user_new_online_ratio_r20,
#             'user_old_online_ac20': user_old_online_ac20,
#             'user_old_online_ratio_ad20': user_old_online_ratio_ad20,
#             'region_list_gmv_new_member_offline': region_list_gmv_new_member_offline,
#             'region_list_gmv_old_member_offline': region_list_gmv_old_member_offline,
#             'region_list_user_new_offline': region_list_user_new_offline,
#             'region_list_user_old_offline': region_list_user_old_offline,
#             'image_path': screenshot_putout_2
#         },
#         'part3': {
#             'gmv_ttl_offline_red_list': gmv_ttl_offline_red_list,
#             'gmv_ttl_online_red_list': gmv_ttl_online_red_list,
#             'num_user_offline_e13': num_user_offline_e13,
#             'num_user_offline_ratio_f13': num_user_offline_ratio_f13,
#             'num_gmv_offline_g13': num_gmv_offline_g13,
#             'num_gmv_offline_ratio_h13': num_gmv_offline_ratio_h13,
#             'num_avg_spend_offline_ratio_j13': num_avg_spend_offline_ratio_j13,
#             'num_user_online_e19': num_user_online_e19,
#             'num_user_online_ratio_f19': num_user_online_ratio_f19,
#             'num_gmv_online_g19': num_gmv_online_g19,
#             'num_gmv_online_ratio_h19': num_gmv_online_ratio_h19,
#             'num_avg_spend_online_ratio_j19': num_avg_spend_online_ratio_j19,
#             'image_path': screenshot_putout_3
#         },
#         'part4': {
#             'user_num_shine_offline_s13': user_num_shine_offline_s13,
#             'user_num_shine_ratio_offline_t13': user_num_shine_ratio_offline_t13,
#             'gmv_num_shine_offline_u13': gmv_num_shine_offline_u13,
#             'gmv_num_shine_ratio_offline_v13': gmv_num_shine_ratio_offline_v13,
#             'gmv_avg_speed_shine_ratio_offline_x13': gmv_avg_speed_shine_ratio_offline_x13,
#             'region_list_gmv_shine_offline': region_list_gmv_shine_offline,
#             'user_num_shine_online_s19': user_num_shine_online_s19,
#             'gmv_num_shine_online_u19': gmv_num_shine_online_u19,
#             'gmv_num_shine_ratio_online_v19': gmv_num_shine_ratio_online_v19,
#             'image_path': screenshot_putout_4
#         },
#         'part5': {
#             'user_num_black_offline_ag13': user_num_black_offline_ag13,
#             'user_num_black_ratio_offline_ah13': user_num_black_ratio_offline_ah13,
#             'gmv_num_black_offline_ai13': gmv_num_black_offline_ai13,
#             'gmv_num_black_ratio_offline_aj13': gmv_num_black_ratio_offline_aj13,
#             'gmv_avg_spend_black_ratio_offline_al13': gmv_avg_spend_black_ratio_offline_al13,
#             'user_num_black_online_ag19': user_num_black_online_ag19,
#             'user_num_black_ratio_online_ah19': user_num_black_ratio_online_ah19,
#             'gmv_num_black_online_ai19': gmv_num_black_online_ai19,
#             'gmv_num_black_ratio_online_aj19': gmv_num_black_ratio_online_aj19,
#             'gmv_avg_spend_black_ratio_offline_al19': gmv_avg_spend_black_ratio_offline_al19,
#             'region_list_gmv_black_offline': region_list_gmv_black_offline,
#             'region_list_gmv_black_online': region_list_gmv_black_online,
#             'image_path': screenshot_putout_5
#         },
#         'part6': {
#             'user_num_diamond_offline_au13': user_num_diamond_offline_au13,
#             'user_num_diamond_ratio_offline_av13': user_num_diamond_ratio_offline_av13,
#             'gmv_num_diamond_offline_aw13': gmv_num_diamond_offline_aw13,
#             'gmv_num_diamond_ratio_offline_ax13': gmv_num_diamond_ratio_offline_ax13,
#             'gmv_avg_spend_diamond_ratio_offline_az13': gmv_avg_spend_diamond_ratio_offline_az13,
#             'user_num_diamond_online_au19': user_num_diamond_online_au19,
#             'user_num_diamond_ratio_online_av19': user_num_diamond_ratio_online_av19,
#             'gmv_num_diamond_online_aw19': gmv_num_diamond_online_aw19,
#             'gmv_num_diamond_ratio_online_ax19': gmv_num_diamond_ratio_online_ax19,
#             'gmv_avg_spend_diamond_ratio_offline_az19': gmv_avg_spend_diamond_ratio_offline_az19,
#             'region_list_gmv_diamond_offline': region_list_gmv_diamond_offline,
#             'region_list_gmv_diamond_online': region_list_gmv_diamond_online,
#             'image_path': screenshot_putout_6
#         },
#         'part7': {
#             'user_num_gold_offline_bi13': user_num_gold_offline_bi13,
#             'user_num_gold_ratio_offline_bj13': user_num_gold_ratio_offline_bj13,
#             'gmv_num_gold_offline_bk13': gmv_num_gold_offline_bk13,
#             'gmv_num_gold_ratio_offline_bl13': gmv_num_gold_ratio_offline_bl13,
#             'gmv_avg_spend_gold_offline_bm13': gmv_avg_spend_gold_offline_bm13,
#             'gmv_avg_spend_gold_ratio_offline_bn13': gmv_avg_spend_gold_ratio_offline_bn13,
#             'user_num_gold_online_bi19': user_num_gold_online_bi19,
#             'user_num_gold_ratio_online_bj19': user_num_gold_ratio_online_bj19,
#             'gmv_num_gold_online_bk19': gmv_num_gold_online_bk19,
#             'gmv_num_gold_ratio_online_bl19': gmv_num_gold_ratio_online_bl19,
#             'gmv_avg_spend_gold_ratio_online_bn19': gmv_avg_spend_gold_ratio_online_bn19,
#             'image_path': screenshot_putout_7
#         }
#     }
#
#     # get_send_mail.send_combined_email(analyze_data)
#
#     get_send_mail_test.send_combined_email(data)



