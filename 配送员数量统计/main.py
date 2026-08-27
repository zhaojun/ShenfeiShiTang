# -*- coding: utf-8 -*-
import pandas as pd
import json
from collections import defaultdict
import os
from datetime import datetime
import re

CONFIG_FILE = r"config.json"
DEBUG_ROW = True  # 核对数据时打开，正式统计可改为False

def get_date_from_filename(file_full_path):
    file_name = os.path.basename(file_full_path)
    match_std = re.search(r"(\d{4}-\d{1,2}-\d{1,2})", file_name)
    if match_std:
        return match_std.group(1)
    match_cn = re.search(r"(\d{1,2})月(\d{1,2})日", file_name)
    if match_cn:
        month = match_cn.group(1).zfill(2)
        day = match_cn.group(2).zfill(2)
        year = str(datetime.now().year)
        return f"{year}-{month}-{day}"
    return datetime.now().strftime("%Y-%m-%d")

def load_all_config():
    if not os.path.exists(CONFIG_FILE):
        print(f"错误：未找到 {CONFIG_FILE}")
        return None
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        print("✅ 成功读取配置文件 config.json")
        return cfg
    except Exception as e:
        print(f"读取配置失败：{str(e)}")
        return None

def match_deliveryman(address, delivery_map):
    """【精确匹配】地址去除首尾空格后完全相等才匹配，无模糊包含"""
    if pd.isna(address):
        return None
    addr = str(address).strip()
    for name, target_addr_list in delivery_map.items():
        for target in target_addr_list:
            target_clean = str(target).strip()
            if addr == target_clean:
                return name
    return None

def get_dish_count(cell_val):
    """单元格份数计算：空/0返回0；纯数字取数值；文字菜品统一1份"""
    if pd.isna(cell_val) or str(cell_val).strip() == "":
        return 0
    s = str(cell_val).strip()
    if s.isdigit():
        num = int(s)
        return num if num > 0 else 0
    try:
        num = float(s)
        return int(num) if num > 0 else 0
    except:
        return 1

def validate_columns(total_cols, main_cols, side_cols, addr_col):
    """前置校验列索引，拦截越界、主副菜重复、地址列冲突"""
    all_idx = main_cols + side_cols
    for idx in all_idx + [addr_col]:
        if idx < 0 or idx >= total_cols:
            print(f"❌ 列索引 {idx} 超出表格总列数 {total_cols}")
            return False
    repeat = set(main_cols) & set(side_cols)
    if repeat:
        print(f"❌ 配置错误：主菜/副菜重复列 {repeat}，统计份数重复累加！")
        return False
    if addr_col in all_idx:
        print("❌ 地址列与菜品列重复，数据读取错乱！")
        return False
    print("✅ 所有列索引校验通过")
    return True

def main():
    cfg = load_all_config()
    if cfg is None:
        input("按回车退出...")
        return

    excel_cfg = cfg["excel_config"]
    delivery_map = cfg["delivery_man_map"]

    excel_path = excel_cfg["excel_file_path"]
    main_idx_list = excel_cfg["main_dish_index"]
    side_idx_list = excel_cfg["side_dish_check_index"]
    addr_col_no = excel_cfg["address_col_index"]

    print("===== 午餐订餐配送统计工具 =====")
    print("1 = 按人次统计（一行订单算1人次）")
    print("2 = 按菜品份数统计（主菜+副菜全部累加）")
    mode = input("请输入数字1/2选择统计模式：").strip()
    if mode not in ["1", "2"]:
        print("输入错误，仅支持1或2")
        input()
        return

    # 读取Excel
    try:
        df = pd.read_excel(excel_path)
        total_row = df.shape[0]
        total_cols = df.shape[1]
        print(f"✅ 读取表格完成，总行：{total_row}，总列：{total_cols}")
        if total_row == 0:
            print("❌ Excel无订单数据")
            input()
            return
    except Exception as e:
        print(f"❌ Excel读取失败：{str(e)}")
        input()
        return

    # Excel A=1 转为DataFrame 0起始索引
    # main_cols = [x - 1 for x in main_idx_list]
    # side_cols = [x - 1 for x in side_idx_list]
    # addr_col = addr_col_no - 1
    main_cols = main_idx_list
    side_cols = side_idx_list
    addr_col = addr_col_no
    # 校验列配置
    if not validate_columns(total_cols, main_cols, side_cols, addr_col):
        input("修正config后重新运行，回车退出")
        return

    stat_result = defaultdict(lambda: {"主菜品": 0, "仅副菜品": 0, "合计": 0})
    unmatch_addr_count = 0

    for row_no, (_, row) in enumerate(df.iterrows(), start=1):
        # 计算主菜总份数
        main_total = 0
        for c in main_cols:
            main_total += get_dish_count(row.iloc[c])
        # 计算副菜总份数
        side_total = 0
        for c in side_cols:
            side_total += get_dish_count(row.iloc[c])

        has_main = main_total > 0
        only_side = (main_total == 0) and (side_total > 0)
        no_food = (main_total == 0) and (side_total == 0)

        # 无任何菜品直接跳过，不计入任何统计
        if no_food:
            if DEBUG_ROW:
                print(f"第{row_no}行：无菜品，跳过")
            continue

        # 读取地址，捕获列越界异常
        try:
            addr_val = row.iloc[addr_col]
        except Exception as e:
            unmatch_addr_count += 1
            if DEBUG_ROW:
                print(f"第{row_no}行：地址列读取失败 {str(e)}")
            continue

        deliver_name = match_deliveryman(addr_val, delivery_map)
        if deliver_name is None:
            unmatch_addr_count += 1
            if DEBUG_ROW:
                print(f"第{row_no}行：地址【{addr_val}】无精确匹配配送员")
            continue

        if DEBUG_ROW:
            print(f"第{row_no}行 | 归属:{deliver_name} | 地址:{addr_val} | 主菜:{main_total} 副菜:{side_total} | 含主菜:{has_main} 仅副菜:{only_side}")

        # 分模式统计
        if mode == "1":
            # 人次模式：一行固定1人次
            if has_main:
                stat_result[deliver_name]["主菜品"] += 1
            elif only_side:
                stat_result[deliver_name]["仅副菜品"] += 1
            stat_result[deliver_name]["合计"] += 1
        else:
            # 份数模式：主菜、副菜全部计入合计
            stat_result[deliver_name]["主菜品"] += main_total
            if only_side:
                stat_result[deliver_name]["仅副菜品"] += side_total
            stat_result[deliver_name]["合计"] += main_total + side_total

    # 控制台输出汇总
    print("\n==================== 统计完成 ====================")
    unit = "人次" if mode == "1" else "份数"
    for name, data in stat_result.items():
        print(f"\n配送员：{name}")
        print(f"  主菜品{unit}：{data['主菜品']}")
        print(f"  仅副菜品{unit}：{data['仅副菜品']}")
        print(f"  合计{unit}：{data['合计']}")
    print(f"\n⚠️ 无精确匹配地址订单总数：{unmatch_addr_count}")

    # 导出Excel报表
    if stat_result:
        file_date = get_date_from_filename(excel_path)
        out_name = f"{file_date}_配送统计结果.xlsx"
        res_df = pd.DataFrame(stat_result).T.reset_index()
        res_df.columns = ["配送员姓名", f"主菜品{unit}", f"仅副菜品{unit}", f"合计{unit}"]
        res_df.to_excel(out_name, index=False)
        print(f"\n✅ 报表已生成：{os.path.abspath(out_name)}")
    else:
        print("\n无匹配配送员数据，请核对地址文本完全一致（空格、符号不能差）")

    input("\n按回车键关闭窗口...")

if __name__ == "__main__":
    main()