# -*- coding: utf-8 -*-
import pandas as pd
import json
from collections import defaultdict
import os

# 配置文件固定名称，和py同目录
CONFIG_FILE = r"config.json"


def load_all_config():
    """加载外部json全部配置"""
    if not os.path.exists(CONFIG_FILE):
        print(f"错误：当前目录未找到配置文件 {CONFIG_FILE}")
        return None
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        print("✅ 成功读取外部配置文件 config.json")
        return cfg
    except Exception as e:
        print(f"读取配置文件失败：{str(e)}")
        return None


def match_deliveryman(address, delivery_map):
    """精确匹配配送员（完整相等匹配）"""
    if pd.isna(address):
        return None
    addr = str(address).strip()
    for name, keyword_list in delivery_map.items():
        for keyword in keyword_list:
            if addr == str(keyword).strip():
                return name
    return None


def get_dish_count(cell_val):
    """单元格转份数规则：空/只有空格=0，数字取数值，文字菜品默认1份"""
    if pd.isna(cell_val):
        return 0
    s = str(cell_val).strip()
    if s == "":
        return 0
    if s.isdigit():
        return int(s)
    try:
        return float(s)
    except:
        return 1


def main():
    # 1、加载外部全部配置
    cfg = load_all_config()
    if cfg is None:
        input("按回车退出...")
        return

    excel_cfg = cfg["excel_config"]
    delivery_map = cfg["delivery_man_map"]
    # output_file = cfg["output_file_name"]

    # 提取表格配置【！！现在全部为0起始索引，不再减1！！】
    excel_path = excel_cfg["excel_file_path"]
    main_idx_list = excel_cfg["main_dish_index"]      # pandas列索引 0,1,2...
    side_idx_list = excel_cfg["side_dish_check_index"]
    addr_col_no = excel_cfg["address_col_index"]

    # 直接使用，移除 x-1 转换
    main_cols = main_idx_list
    side_cols = side_idx_list
    addr_col = addr_col_no

    # 2、选择统计模式
    print("===== 午餐订餐配送统计工具 =====")
    print("1 = 按人次统计（启用【含主菜 / 仅副菜】区分逻辑，推荐）")
    print("2 = 按菜品份数统计")
    mode = input("请输入数字1/2选择统计模式：").strip()
    if mode not in ["1", "2"]:
        print("输入错误，仅支持输入1或2，程序退出")
        input("回车关闭")
        return

    # 3、读取Excel订单数据
    try:
        df = pd.read_excel(excel_path)
        print(f"✅ 成功读取订单表格，总订单行数：{len(df)}")
    except Exception as e:
        print(f"❌ Excel文件读取失败：{str(e)}")
        input("按回车退出...")
        return

    # 初始化统计容器
    stat_result = defaultdict(lambda: {"含主菜人次": 0, "仅副菜人次": 0})
    unmatch_addr_count = 0
    empty_order_count = 0

    print("\n========== 开始逐行扫描【调试日志开启】 ==========")
    for row_idx, row in df.iterrows():
        # 汇总本行主菜份数 + 明细日志
        main_total = 0
        main_cell_log = []
        for c in main_cols:
            cell_data = row.iloc[c]
            val = get_dish_count(cell_data)
            main_total += val
            main_cell_log.append(f"索引{c}：[{cell_data}] →计数{val}")

        # 汇总本行副菜份数
        side_total = 0
        for c in side_cols:
            side_total += get_dish_count(row.iloc[c])

        # 匹配配送员
        deliver_name = None
        if addr_col < len(row):
            deliver_name = match_deliveryman(row.iloc[addr_col], delivery_map)

        if deliver_name is None:
            unmatch_addr_count += 1
            print(f"行{row_idx+2}｜无法匹配配送员｜主菜:{main_total} 副菜:{side_total}")
            continue

        # 规则分支【严格按照你的需求编写】
        has_main = main_total > 0
        has_side = side_total > 0

        if has_main:
            # 存在主菜，无论有无副菜 → 含主菜人次
            stat_result[deliver_name]["含主菜人次"] += 1
            print(f"行{row_idx+2}｜{deliver_name} →【含主菜订单】主:{main_total} 副:{side_total} |明细:{main_cell_log}")
        elif has_side:
            # 无主菜、有副菜 → 仅副菜人次
            stat_result[deliver_name]["仅副菜人次"] += 1
            print(f"行{row_idx+2}｜{deliver_name} →【仅副菜订单】副:{side_total}")
        else:
            # 主菜副菜全都没有，空订单跳过
            empty_order_count += 1
            print(f"行{row_idx+2}｜{deliver_name} →【空订单，不统计】")

    # 控制台输出汇总
    print("\n==================== 统计汇总结果 ====================")
    for name, data in stat_result.items():
        total = data["含主菜人次"] + data["仅副菜人次"]
        print(f"\n配送员：{name}")
        print(f"  含主菜人次：{data['含主菜人次']}")
        print(f"  仅副菜人次：{data['仅副菜人次']}")
        print(f"  有效订单合计：{total}")

    print(f"\n无法匹配地址订单数量：{unmatch_addr_count}")
    print(f"无任何菜品空订单数量：{empty_order_count}")

    # # 导出Excel
    # res_df = pd.DataFrame(stat_result).T.reset_index()
    # res_df.columns = ["配送员", "含主菜人次", "仅副菜人次"]
    # res_df["有效订单合计"] = res_df["含主菜人次"] + res_df["仅副菜人次"]
    # res_df.to_excel(output_file, index=False)
    # print(f"\n✅ 统计文件已输出：{output_file}")


if __name__ == "__main__":
    main()
    input("\n按回车键关闭窗口...")