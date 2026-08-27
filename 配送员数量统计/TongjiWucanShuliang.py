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
    """地址模糊匹配配送员"""
    if pd.isna(address):
        return None
    addr = str(address).strip()
    for name, keyword_list in delivery_map.items():
        for keyword in keyword_list:
            if keyword in addr:
                return name
    return None


def get_dish_count(cell_val):
    """单元格转份数规则：空=0，数字取数值，文字菜品默认1份"""
    if pd.isna(cell_val) or str(cell_val).strip() == "":
        return 0
    s = str(cell_val).strip()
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
    output_file = cfg["output_file_name"]

    # 提取表格配置
    excel_path = excel_cfg["excel_file_path"]
    main_idx_list = excel_cfg["main_dish_index"]  # 主菜列号数组 A=1
    side_idx_list = excel_cfg["side_dish_check_index"]  # 副菜列号数组
    addr_col_no = excel_cfg["address_col_index"]  # 地址列号

    # 2、选择统计模式
    print("===== 午餐订餐配送统计工具 =====")
    print("1 = 按人次统计（一行订单算1人次）")
    print("2 = 按菜品份数统计（累加所有菜品数量）")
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

    # 转换Excel列号(A=1)为DataFrame内部索引(从0开始)
    main_cols = [x - 1 for x in main_idx_list]
    side_cols = [x - 1 for x in side_idx_list]
    addr_col = addr_col_no - 1

    # 初始化统计容器
    stat_result = defaultdict(lambda: {"主菜品": 0, "仅副菜品": 0})
    unmatch_addr_count = 0

    # 4、逐行遍历统计订单
    for _, row in df.iterrows():
        # 计算该行所有主菜总份数
        main_total = 0
        for c in main_cols:
            if c < len(row):
                main_total += get_dish_count(row.iloc[c])

        # 计算该行所有副菜总份数
        side_total = 0
        for c in side_cols:
            if c < len(row):
                side_total += get_dish_count(row.iloc[c])

        has_main = main_total > 0

        # 匹配配送员
        if addr_col >= len(row):
            deliver_name = None
        else:
            deliver_name = match_deliveryman(row.iloc[addr_col], delivery_map)

        if deliver_name is None:
            unmatch_addr_count += 1
            continue

        # 根据模式分别统计
        if mode == "1":
            # 人次模式：一行只计数1
            if has_main:
                stat_result[deliver_name]["主菜品"] += 1
            elif side_total > 0:
                stat_result[deliver_name]["仅副菜品"] += 1
        else:
            # 份数模式：累加菜品数量
            stat_result[deliver_name]["主菜品"] += main_total
            if not has_main:
                stat_result[deliver_name]["仅副菜品"] += side_total

    # 5、控制台打印汇总结果
    print("\n==================== 统计完成 ====================")
    unit = "人次" if mode == "1" else "份数"
    for name, data in stat_result.items():
        total = data["主菜品"] + data["仅副菜品"]
        print(f"\n配送员：{name}")
        print(f"  主菜品{unit}：{data['主菜品']}")
        print(f"  仅副菜品{unit}：{data['仅副菜品']}")
        print(f"  合计{unit}：{total}")
    print(f"\n⚠️ 地址无法匹配配送员的订单总数：{unmatch_addr_count}")

    # 6、导出结果Excel
    res_df = pd.DataFrame(stat_result).T.reset_index()
    res_df.columns = ["配送员", f"主菜品{unit}", f"仅副菜品{unit}"]
    res_df[f"合计{unit}"] = res_df[f"主菜品{unit}"] + res_df[f"仅副菜品{unit}"]
    res_df.to_excel(output_file, index=False)
    print(f"\n✅ 统计结果已生成：{output_file}")


if __name__ == "__main__":
    main()
    input("\n按回车键关闭窗口...")