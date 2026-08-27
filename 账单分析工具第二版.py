#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
沈飞账单分析工具
功能：
1. 统计总欠款额度、总预存额度
2. 按条件筛选并导出Excel：
   - X天内未结账客户
   - 欠款额度排名前N
   - 多次要款未结账客户
   - 从未结过账客户
"""

import os
import re
import sys
import zipfile
import tempfile
import shutil
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext


# ==================== Excel 修复与读取 ====================

def fix_xlsx_filter(input_path, output_path):
    """修复xlsx中导致openpyxl报错的空值customFilter"""
    extract_dir = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(input_path, 'r') as z:
            z.extractall(extract_dir)

        worksheets_dir = os.path.join(extract_dir, 'xl', 'worksheets')
        if os.path.isdir(worksheets_dir):
            for fname in os.listdir(worksheets_dir):
                if not fname.endswith('.xml'):
                    continue
                fpath = os.path.join(worksheets_dir, fname)
                with open(fpath, 'r', encoding='utf-8') as f:
                    content = f.read()
                # 移除val为空的customFilter，以及整个有问题的filterColumn
                content = re.sub(
                    r'<filterColumn[^>]*>(?:(?!</filterColumn>).)*?val=""(?:(?!</filterColumn>).)*?</filterColumn>',
                    '', content, flags=re.DOTALL
                )
                with open(fpath, 'w', encoding='utf-8') as f:
                    f.write(content)

        # 重新打包
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for root, dirs, files in os.walk(extract_dir):
                for file in files:
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, extract_dir)
                    zout.write(file_path, arcname)
        return True
    except Exception as e:
        print(f"修复xlsx失败: {e}")
        return False
    finally:
        shutil.rmtree(extract_dir, ignore_errors=True)


def load_bill_excel(file_path):
    """加载账单Excel，自动处理兼容性问题，返回主表DataFrame"""
    # 先尝试直接读取
    try:
        df = pd.read_excel(file_path, sheet_name='A')
        return df
    except Exception:
        pass

    # 直接读取失败，尝试修复
    fixed_path = os.path.join(tempfile.gettempdir(), 'bill_fixed.xlsx')
    if fix_xlsx_filter(file_path, fixed_path):
        try:
            df = pd.read_excel(fixed_path, sheet_name='A')
            return df
        except Exception as e:
            raise RuntimeError(f"修复后仍无法读取: {e}")
    else:
        raise RuntimeError("无法修复该Excel文件")


# ==================== 数据清洗 ====================

def clean_data(df):
    """清洗账单数据，返回清洗后的DataFrame"""
    # 跳过第一行汇总行（编号为空且合计欠款很大）
    df = df.iloc[1:].reset_index(drop=True)

    # 确保关键列存在
    required = ['编号', '最后消费\n日期', '唯一ID', '电话', '地址',
                '预存\n余额', '合计\n欠款', '订餐消费\n金额', '记账\n消费',
                '已结', '标记', '上次结账\n日期']
    for col in required:
        if col not in df.columns:
            df[col] = None

    # 数值列转换
    numeric_cols = ['预存\n余额', '合计\n欠款', '订餐消费\n金额', '记账\n消费', '已结']
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    # 解析上次结账日期
    def parse_last_settle(val):
        if pd.isna(val):
            return pd.NaT
        if isinstance(val, datetime):
            return pd.Timestamp(val)
        if isinstance(val, pd.Timestamp):
            return val
        try:
            return pd.to_datetime(val)
        except Exception:
            return pd.NaT

    df['_上次结账日期'] = df['上次结账\n日期'].apply(parse_last_settle)

    # 解析最后消费日期
    def parse_last_consume(val):
        if pd.isna(val):
            return pd.NaT
        if isinstance(val, datetime):
            return pd.Timestamp(val)
        if isinstance(val, pd.Timestamp):
            return val
        # 文本格式如 "4月10日\n消费金额" 跳过
        return pd.NaT

    df['_最后消费日期'] = df['最后消费\n日期'].apply(parse_last_consume)

    # 默认结账日期（2025-01-01）视为从未结账
    default_date = pd.Timestamp('2025-01-01')
    df['_从未结账'] = df['_上次结账日期'].isna() | (df['_上次结账日期'] == default_date)

    return df


# ==================== 统计分析 ====================

def calc_summary(df):
    """计算总览统计"""
    debt_col = '合计\n欠款'
    total_debt = df[df[debt_col] > 0][debt_col].sum()
    total_prepaid = abs(df[df[debt_col] < 0][debt_col].sum())
    total_customers = len(df)
    debt_count = (df[debt_col] > 0).sum()
    prepaid_count = (df[debt_col] < 0).sum()
    settled_count = (df[debt_col] == 0).sum()
    unsettled_mark = (df['标记'] == '未结').sum()
    settled_mark = (df['标记'] == '结清').sum()

    return {
        '总客户数': total_customers,
        '总欠款额度': round(total_debt, 2),
        '总预存额度': round(total_prepaid, 2),
        '净欠款': round(total_debt - total_prepaid, 2),
        '欠款客户数': int(debt_count),
        '预存客户数': int(prepaid_count),
        '结清客户数': int(settled_count),
        '标记未结数': int(unsettled_mark),
        '标记结清数': int(settled_mark),
    }


# ==================== 筛选功能 ====================

def filter_no_settle_days(df, days):
    """筛选X天内一次账都没结过的客户"""
    today = pd.Timestamp(datetime.now().date())
    cutoff = today - timedelta(days=days)

    # 有有效结账日期，且最后结账在cutoff之前
    mask = df['_上次结账日期'].notna() & (df['_上次结账日期'] < cutoff)
    # 排除从未结账的（单独一类）
    mask = mask & (~df['_从未结账'])
    # 排除当前无欠款的
    mask = mask & (df['合计\n欠款'] > 0)

    result = df[mask].copy()
    result['_距今天数'] = (today - result['_上次结账日期']).dt.days
    result = result.sort_values('_距今天数', ascending=False)
    return result


def filter_top_debt(df, n=100):
    """欠款额度排名前N的客户"""
    result = df[df['合计\n欠款'] > 0].copy()
    result = result.sort_values('合计\n欠款', ascending=False).head(n)
    return result


def filter_multiple_unsettled(df):
    """
    好几次要款都没有结账的客户
    判定标准：
    - 标记为"未结"
    - 有订餐消费记录（订餐消费金额 > 0）
    - 已结金额 < 订餐消费金额的30%（即大部分未结）
    - 当前有欠款
    """
    mask = (
        (df['标记'] == '未结') &
        (df['订餐消费\n金额'] > 0) &
        (df['已结'] < df['订餐消费\n金额'] * 0.3) &
        (df['合计\n欠款'] > 0)
    )
    result = df[mask].copy()
    result['_未结比例'] = (1 - result['已结'] / result['订餐消费\n金额']).round(4)
    result = result.sort_values(['_未结比例', '合计\n欠款'], ascending=[False, False])
    return result


def filter_never_settled(df):
    """从来没有结过账的客户"""
    mask = df['_从未结账'] & (df['合计\n欠款'] > 0)
    result = df[mask].copy()
    result = result.sort_values('合计\n欠款', ascending=False)
    return result


# ==================== 导出 ====================

EXPORT_COLUMNS = [
    '编号', '唯一ID', '电话', '地址', '标记',
    '预存\n余额', '合计\n欠款', '订餐消费\n金额', '记账\n消费', '已结',
    '最后消费\n日期', '上次结账\n日期'
]


def export_to_excel(df, output_path, title="筛选结果"):
    """导出筛选结果到Excel"""
    # 选择要导出的列
    cols = [c for c in EXPORT_COLUMNS if c in df.columns]
    export_df = df[cols].copy()

    # 重命名列（去掉换行符，更友好）
    rename_map = {
        '预存\n余额': '预存余额',
        '合计\n欠款': '合计欠款',
        '订餐消费\n金额': '订餐消费金额',
        '记账\n消费': '记账消费',
        '最后消费\n日期': '最后消费日期',
        '上次结账\n日期': '上次结账日期',
    }
    export_df = export_df.rename(columns=rename_map)

    # 添加额外计算列
    if '_距今天数' in df.columns:
        export_df['距今天数'] = df['_距今天数'].values
    if '_未结比例' in df.columns:
        export_df['未结比例'] = (df['_未结比例'].values * 100).round(1).astype(str) + '%'

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        export_df.to_excel(writer, sheet_name=title, index=False)

        # 调整列宽
        worksheet = writer.sheets[title]
        for i, col in enumerate(export_df.columns, 1):
            max_len = max(
                export_df[col].astype(str).map(len).max() if len(export_df) > 0 else 10,
                len(str(col))
            )
            worksheet.column_dimensions[chr(64 + i) if i <= 26 else 'A' + chr(64 + i - 26)].width = min(max_len + 4, 40)

    return len(export_df)


# ==================== GUI ====================

class BillAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("沈飞账单分析工具 v1.0")
        self.root.geometry("900x700")
        self.root.minsize(800, 600)

        self.df = None
        self.clean_df = None
        self.file_path = None

        self._build_ui()

    def _build_ui(self):
        # 顶部文件选择区
        top_frame = ttk.LabelFrame(self.root, text="文件选择", padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=5)

        self.file_var = tk.StringVar()
        ttk.Entry(top_frame, textvariable=self.file_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(top_frame, text="浏览...", command=self.browse_file).pack(side=tk.LEFT, padx=5)
        ttk.Button(top_frame, text="加载并分析", command=self.load_and_analyze).pack(side=tk.LEFT, padx=5)

        # 统计结果区
        stat_frame = ttk.LabelFrame(self.root, text="总览统计", padding=10)
        stat_frame.pack(fill=tk.X, padx=10, pady=5)

        self.stat_labels = {}
        stat_keys = ['总客户数', '总欠款额度', '总预存额度', '净欠款',
                     '欠款客户数', '预存客户数', '结清客户数', '标记未结数']
        for i, key in enumerate(stat_keys):
            row = i // 4
            col = i % 4
            ttk.Label(stat_frame, text=f"{key}:", font=('微软雅黑', 10, 'bold')).grid(
                row=row, column=col * 2, sticky=tk.E, padx=(10, 2), pady=3)
            lbl = ttk.Label(stat_frame, text="--", foreground="#1565C0", font=('微软雅黑', 10))
            lbl.grid(row=row, column=col * 2 + 1, sticky=tk.W, padx=(0, 10), pady=3)
            self.stat_labels[key] = lbl

        # 筛选功能区
        filter_frame = ttk.LabelFrame(self.root, text="筛选导出", padding=10)
        filter_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # 功能1：X天未结账
        f1 = ttk.Frame(filter_frame)
        f1.pack(fill=tk.X, pady=5)
        ttk.Label(f1, text="① ", width=3).pack(side=tk.LEFT)
        ttk.Label(f1, text="X天内未结账：").pack(side=tk.LEFT)
        self.days_var = tk.StringVar(value="30")
        ttk.Entry(f1, textvariable=self.days_var, width=8).pack(side=tk.LEFT, padx=5)
        ttk.Label(f1, text="天").pack(side=tk.LEFT)
        ttk.Button(f1, text="筛选并导出", command=lambda: self.do_filter('days')).pack(side=tk.LEFT, padx=10)

        # 功能2：欠款排名前N
        f2 = ttk.Frame(filter_frame)
        f2.pack(fill=tk.X, pady=5)
        ttk.Label(f2, text="② ", width=3).pack(side=tk.LEFT)
        ttk.Label(f2, text="欠款额度排名前：").pack(side=tk.LEFT)
        self.topn_var = tk.StringVar(value="100")
        ttk.Entry(f2, textvariable=self.topn_var, width=8).pack(side=tk.LEFT, padx=5)
        ttk.Label(f2, text="名").pack(side=tk.LEFT)
        ttk.Button(f2, text="筛选并导出", command=lambda: self.do_filter('top')).pack(side=tk.LEFT, padx=10)

        # 功能3：多次要款未结账
        f3 = ttk.Frame(filter_frame)
        f3.pack(fill=tk.X, pady=5)
        ttk.Label(f3, text="③ ", width=3).pack(side=tk.LEFT)
        ttk.Label(f3, text="多次要款未结账（标记未结+消费多+已结少）").pack(side=tk.LEFT)
        ttk.Button(f3, text="筛选并导出", command=lambda: self.do_filter('multiple')).pack(side=tk.LEFT, padx=10)

        # 功能4：从未结账
        f4 = ttk.Frame(filter_frame)
        f4.pack(fill=tk.X, pady=5)
        ttk.Label(f4, text="④ ", width=3).pack(side=tk.LEFT)
        ttk.Label(f4, text="从来没有结过账的客户").pack(side=tk.LEFT)
        ttk.Button(f4, text="筛选并导出", command=lambda: self.do_filter('never')).pack(side=tk.LEFT, padx=10)

        # 全部导出
        f5 = ttk.Frame(filter_frame)
        f5.pack(fill=tk.X, pady=5)
        ttk.Label(f5, text="⑤ ", width=3).pack(side=tk.LEFT)
        ttk.Label(f5, text="一键导出全部4类筛选结果").pack(side=tk.LEFT)
        ttk.Button(f5, text="全部导出", command=self.export_all).pack(side=tk.LEFT, padx=10)

        # 日志输出区
        log_frame = ttk.LabelFrame(self.root, text="运行日志", padding=5)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=8, font=('Consolas', 9), wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.insert(tk.END, "请选择账单Excel文件并点击「加载并分析」...\n")
        self.log_text.config(state=tk.DISABLED)

    def log(self, msg):
        self.log_text.config(state=tk.NORMAL)
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END, f"[{timestamp}] {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="选择账单Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.file_var.set(path)

    def load_and_analyze(self):
        path = self.file_var.get().strip()
        if not path:
            messagebox.showwarning("提示", "请先选择Excel文件")
            return
        if not os.path.exists(path):
            messagebox.showerror("错误", "文件不存在")
            return

        try:
            self.log(f"正在加载文件: {os.path.basename(path)}")
            self.root.config(cursor="wait")
            self.root.update()

            self.df = load_bill_excel(path)
            self.file_path = path
            self.log(f"原始数据: {len(self.df)} 行, {len(self.df.columns)} 列")

            self.clean_df = clean_data(self.df)
            self.log(f"清洗后: {len(self.clean_df)} 条客户记录")

            summary = calc_summary(self.clean_df)
            for key, lbl in self.stat_labels.items():
                val = summary.get(key, '--')
                if isinstance(val, float):
                    lbl.config(text=f"{val:,.2f} 元")
                else:
                    lbl.config(text=f"{val:,} 人")

            self.log("=" * 50)
            self.log(f"总欠款额度: {summary['总欠款额度']:,.2f} 元")
            self.log(f"总预存额度: {summary['总预存额度']:,.2f} 元")
            self.log(f"净欠款: {summary['净欠款']:,.2f} 元")
            self.log(f"欠款客户: {summary['欠款客户数']} 人 | 预存客户: {summary['预存客户数']} 人")
            self.log("=" * 50)
            self.log("分析完成！可使用下方筛选功能导出结果。")

        except Exception as e:
            self.log(f"错误: {e}")
            messagebox.showerror("加载失败", str(e))
        finally:
            self.root.config(cursor="")

    def _check_loaded(self):
        if self.clean_df is None:
            messagebox.showwarning("提示", "请先加载并分析账单文件")
            return False
        return True

    def do_filter(self, filter_type):
        if not self._check_loaded():
            return

        try:
            if filter_type == 'days':
                days = int(self.days_var.get())
                result = filter_no_settle_days(self.clean_df, days)
                title = f"{days}天未结账"
                default_name = f"{days}天未结账客户.xlsx"
                self.log(f"筛选 {days} 天内未结账客户...")

            elif filter_type == 'top':
                n = int(self.topn_var.get())
                result = filter_top_debt(self.clean_df, n)
                title = f"欠款前{n}"
                default_name = f"欠款额度排名前{n}.xlsx"
                self.log(f"筛选欠款额度排名前 {n} 客户...")

            elif filter_type == 'multiple':
                result = filter_multiple_unsettled(self.clean_df)
                title = "多次要款未结"
                default_name = "多次要款未结账客户.xlsx"
                self.log("筛选多次要款未结账客户...")

            elif filter_type == 'never':
                result = filter_never_settled(self.clean_df)
                title = "从未结账"
                default_name = "从未结过账客户.xlsx"
                self.log("筛选从未结过账客户...")

            else:
                return

            self.log(f"匹配到 {len(result)} 条记录")

            if len(result) == 0:
                messagebox.showinfo("结果", "没有找到符合条件的记录")
                return

            # 选择保存路径
            save_path = filedialog.asksaveasfilename(
                title="保存筛选结果",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Excel文件", "*.xlsx")]
            )
            if not save_path:
                self.log("用户取消保存")
                return

            count = export_to_excel(result, save_path, title)
            self.log(f"已导出 {count} 条记录到: {save_path}")
            messagebox.showinfo("导出成功", f"已导出 {count} 条记录到:\n{save_path}")

        except ValueError as e:
            messagebox.showerror("参数错误", f"请输入有效的数字: {e}")
        except Exception as e:
            self.log(f"错误: {e}")
            messagebox.showerror("筛选失败", str(e))

    def export_all(self):
        if not self._check_loaded():
            return

        save_dir = filedialog.askdirectory(title="选择导出目录")
        if not save_dir:
            return

        try:
            self.root.config(cursor="wait")
            self.root.update()

            results = {
                '30天未结账客户': filter_no_settle_days(self.clean_df, 30),
                '欠款额度排名前100': filter_top_debt(self.clean_df, 100),
                '多次要款未结账客户': filter_multiple_unsettled(self.clean_df),
                '从未结过账客户': filter_never_settled(self.clean_df),
            }

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            summary_lines = []

            for name, result in results.items():
                fname = f"{name}_{timestamp}.xlsx"
                fpath = os.path.join(save_dir, fname)
                count = export_to_excel(result, fpath, name)
                summary_lines.append(f"  {name}: {count} 条")
                self.log(f"导出 {name}: {count} 条 -> {fpath}")

            self.log("全部导出完成！")
            messagebox.showinfo("全部导出完成",
                                "已导出以下文件:\n" + "\n".join(summary_lines) +
                                f"\n\n保存目录: {save_dir}")

        except Exception as e:
            self.log(f"错误: {e}")
            messagebox.showerror("导出失败", str(e))
        finally:
            self.root.config(cursor="")


def main():
    root = tk.Tk()
    # 设置中文字体
    try:
        style = ttk.Style()
        style.configure('.', font=('微软雅黑', 10))
    except Exception:
        pass

    app = BillAnalyzerApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
