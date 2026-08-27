import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont
import re
import os

EPS = 0.01

class BillAnalyzerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("账单分析工具")
        self.df = None
        self.file_path = None
        self.current_customer_data = None
        self.current_detail = None

        # 文件选择区
        frame_file = ttk.LabelFrame(root, text="文件选择")
        frame_file.pack(fill=tk.X, padx=8, pady=4)
        self.var_filepath = tk.StringVar()
        ttk.Entry(frame_file, textvariable=self.var_filepath, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5, pady=5)
        ttk.Button(frame_file, text="浏览", command=self.select_file).pack(side=tk.LEFT, padx=2)
        ttk.Button(frame_file, text="加载分析", command=self.load_and_parse).pack(side=tk.LEFT, padx=2)

        # 总览统计
        frame_stat = ttk.LabelFrame(root, text="总览统计")
        frame_stat.pack(fill=tk.X, padx=8, pady=4)
        self.text_stat = scrolledtext.ScrolledText(frame_stat, height=6)
        self.text_stat.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 筛选导出
        frame_filter = ttk.LabelFrame(root, text="筛选导出")
        frame_filter.pack(fill=tk.X, padx=8, pady=4)
        ttk.Label(frame_filter, text="天数:").grid(row=0, column=0)
        self.var_days = tk.StringVar(value="30")
        ttk.Entry(frame_filter, textvariable=self.var_days, width=8).grid(row=0, column=1)
        ttk.Label(frame_filter, text="前N名:").grid(row=0, column=2)
        self.var_topn = tk.StringVar(value="100")
        ttk.Entry(frame_filter, textvariable=self.var_topn, width=8).grid(row=0, column=3)
        ttk.Button(frame_filter, text="X天未结账", command=self.export_xdays_no_settle).grid(row=1, column=0, pady=4)
        ttk.Button(frame_filter, text="欠款前N", command=self.export_top_debt).grid(row=1, column=1)
        ttk.Button(frame_filter, text="多次催款未结", command=self.export_many_dun).grid(row=1, column=2)
        ttk.Button(frame_filter, text="从未结账", command=self.export_never_settle).grid(row=1, column=3)

        # 客户查账(唯一ID / Excel行号)
        frame_query = ttk.LabelFrame(root, text="🔍客户查账(唯一ID / Excel行号)")
        frame_query.pack(fill=tk.X, padx=8, pady=4)
        ttk.Label(frame_query, text="输入ID或行号：").grid(row=0, column=0, sticky="w", padx=3, pady=3)
        self.var_query_input = tk.StringVar()
        ttk.Entry(frame_query, textvariable=self.var_query_input, width=25).grid(row=0, column=1, padx=3, pady=3)
        ttk.Button(frame_query, text="查询客户", command=self.query_customer).grid(row=0, column=2, padx=3, pady=3)
        ttk.Button(frame_query, text="导出Excel", command=self.export_customer_excel).grid(row=0, column=3, padx=3, pady=3)
        ttk.Button(frame_query, text="导出图片", command=self.export_customer_image).grid(row=0, column=4, padx=3, pady=3)
        self.text_query = scrolledtext.ScrolledText(frame_query, height=8)
        self.text_query.grid(row=1, column=0, columnspan=5, sticky="nsew", padx=5, pady=5)
        frame_query.grid_rowconfigure(1, weight=1)

        # 运行日志
        frame_log = ttk.LabelFrame(root, text="运行日志")
        frame_log.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)
        self.text_log = scrolledtext.ScrolledText(frame_log, height=5)
        self.text_log.pack(fill=tk.BOTH, expand=True)

    def log(self, msg):
        self.text_log.insert(tk.END, f"{msg}\n")
        self.text_log.see(tk.END)
        self.root.update_idletasks()

    def select_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if path:
            self.var_filepath.set(path)
            self.file_path = path

    # 列名模糊匹配工具
    def get_match(self, col_list, target_key):
        for c in col_list:
            if target_key in str(c):
                return c
        return None

    def load_and_parse(self):
        if not self.file_path:
            messagebox.showwarning("提示", "先选择文件")
            return
        self.log("开始加载文件...")
        try:
            wb = load_workbook(self.file_path, data_only=True)
            ws = wb["A"]
            all_rows = list(ws.iter_rows(values_only=True))
            if len(all_rows) < 2:
                messagebox.showerror("错误", "表格数据不足")
                return

            # 清洗表头，去除换行、空格
            raw_header = all_rows[0]
            clean_header = []
            for h in raw_header:
                if h is None:
                    clean_header.append(f"未知_{len(clean_header)}")
                else:
                    s = str(h)
                    s = re.sub(r"\s+", "", s)
                    s = s.replace("\n", "").replace("\r", "")
                    clean_header.append(s)

            # 读取有效数据，记录真实Excel行号
            data_rows = []
            excel_original_row_nos = []
            for idx, r in enumerate(all_rows[1:], start=2):
                if all(v is None or str(v).strip() == "" for v in r):
                    continue
                data_rows.append(r)
                excel_original_row_nos.append(idx)

            self.df = pd.DataFrame(data_rows, columns=clean_header)
            self.df["_excel_row"] = excel_original_row_nos
            self.log(f"读取完成，共 {len(self.df)} 客户")

            # 匹配必需字段
            col_debt = self.get(self.df.columns, "合计欠款")
            col_pay = self.get(self.df.columns, "已结")
            col_order = self.get(self.df.columns, "订餐消费金额")
            col_uid = self.get(self.df.columns, "唯一ID")
            col_tel = self.get(self.df.columns, "电话")
            col_addr = self.get(self.df.columns, "地址")

            miss_list = []
            if not col_debt: miss_list.append("合计欠款")
            if not col_pay: miss_list.append("已结")
            if not col_order: miss_list.append("订餐消费金额")
            if not col_uid: miss_list.append("唯一ID")
            if miss_list:
                self.log(f"❌缺失字段:{','.join(miss_list)}")
                messagebox.showerror("表头错误", f"识别失败列：{','.join(miss_list)}")
                self.df = None
                return

            # 统一标准列名
            self.df.rename(columns={
                col_debt:"合计欠款",
                col_pay:"已结",
                col_order:"订餐消费金额",
                col_uid:"唯一ID",
                col_tel:"电话",
                col_addr:"地址"
            }, inplace=True)

            # 数值转换
            self.df["合计欠款"] = pd.to_numeric(self.df["合计欠款"], errors="coerce").fillna(0)
            self.df["已结"] = pd.to_numeric(self.df["已结"], errors="coerce").fillna(0)
            self.df["订餐消费金额"] = pd.to_numeric(self.df["订餐消费金额"], errors="coerce").fillna(0)

            # 欠款/预存/结清分类
            def get_type(v):
                if v > EPS:
                    return "欠款"
                elif v < -EPS:
                    return "预存"
                else:
                    return "结清"
            self.df["_账户类型"] = self.df["合计欠款"].apply(get_type)
            self.df["_从未结账"] = self.df["已结"] == 0

            self.calc_overview()
            self.log("✅解析完成，可以查账！")
        except Exception as e:
            self.log(f"❌加载异常：{str(e)}")
            messagebox.showerror("加载异常", str(e))
            self.df = None

    # 匹配函数简写
    def get(self, cols, keyword):
        for c in cols:
            if keyword in str(c):
                return c
        return None

    def calc_overview(self):
        df = self.df
        # ==========修复统计逻辑==========
        # 只统计正数欠款，不再混入预存绝对值
        total_debt = df.loc[df["合计欠款"] > EPS, "合计欠款"].sum()
        # 预存总金额 = 所有负数金额取绝对值相加
        total_pre = abs(df.loc[df["合计欠款"] < -EPS, "合计欠款"].sum())

        cnt_debt = len(df[df["_账户类型"]=="欠款"])
        cnt_pre = len(df[df["_账户类型"]=="预存"])
        cnt_clear = len(df[df["_账户类型"]=="结清"])
        cnt_never = len(df[(df["_从未结账"]) & (df["合计欠款"]>EPS)])
        text = f"""====账单总览====
总客户：{len(df)}
总欠款：{total_debt:.2f} 元
总预存：{total_pre:.2f} 元
欠款客户：{cnt_debt} 户
预存客户：{cnt_pre} 户
结清客户：{cnt_clear} 户
从未结账且有欠款：{cnt_never} 户
"""
        self.text_stat.delete(1.0, tk.END)
        self.text_stat.insert(tk.END, text)

    def safe_save(self, out_df, title):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=f"{title}.xlsx")
        if not path:
            return
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            out_df.to_excel(w, index=False)
        self.log(f"导出完成：{os.path.basename(path)}")
        messagebox.showinfo("完成", f"{title}导出成功")

    def export_xdays_no_settle(self):
        if self.df is None:
            messagebox.showwarning("提示", "请先加载文件")
            return
        try:
            days = int(self.var_days.get())
        except:
            messagebox.showerror("错误", "天数输入数字")
            return
        res = self.df[(self.df["合计欠款"]>EPS) & (~self.df["_从未结账"])].copy()
        self.safe_save(res, f"{days}天未结账客户")

    def export_top_debt(self):
        if self.df is None: return
        try:
            n = int(self.var_topn.get())
        except:
            messagebox.showerror("错误", "输入数字")
            return
        res = self.df[self.df["合计欠款"]>EPS].sort_values("合计欠款", ascending=False).head(n).copy()
        self.safe_save(res, f"欠款前{n}名")

    def export_many_dun(self):
        if self.df is None: return
        df = self.df
        cond = (df["合计欠款"]>EPS) & (df["订餐消费金额"]>EPS) & (df["已结"] / df["订餐消费金额"] < 0.3)
        self.safe_save(df[cond].copy(), "多次催款未结清")

    def export_never_settle(self):
        if self.df is None: return
        res = self.df[(self.df["_从未结账"]) & (self.df["合计欠款"]>EPS)].copy()
        self.safe_save(res, "从未结账客户")

    # 客户查询（唯一ID模糊匹配 / 行号精准匹配）第一次尝试
    # 客户查询（唯一ID模糊匹配 / 行号精准匹配）
    # 客户查询（唯一ID模糊匹配 / 行号精准匹配）
    # 客户查询（唯一ID模糊匹配 / 行号精准匹配）

    # 客户查询（唯一ID模糊匹配 / 行号精准匹配）
    def query_customer(self):
        if self.df is None:
            messagebox.showwarning("提示", "请先加载账单文件！")
            return
        q = self.var_query_input.get().strip()
        self.text_query.delete(1.0, tk.END)
        self.current_customer_data = None
        self.current_detail = None
        if not q:
            self.text_query.insert(tk.END, "请输入客户唯一ID 或者 Excel原始行号\n")
            return

        match_df = None
        if q.isdigit():
            target_row = int(q)
            match_df = self.df[self.df["_excel_row"] == target_row]
            self.log(f"行号查询：输入{target_row}，匹配行数={len(match_df)}")
        else:
            match_df = self.df[self.df["唯一ID"].astype(str).str.contains(q, na=False, case=False)]
            self.log(f"ID模糊查询[{q}]，匹配行数={len(match_df)}")

        if len(match_df) == 0:
            self.text_query.insert(tk.END, "❌没有找到匹配客户\n核对唯一ID/行号\n")
            return
        if len(match_df) > 1:
            ids = ",".join(match_df["唯一ID"].astype(str).tolist())
            self.text_query.insert(tk.END, f"⚠️匹配多个客户ID：{ids}\n请输入精确的Excel行号查询\n")
            return

        row_idx = match_df.index[0]
        one = self.df.loc[row_idx]
        self.current_customer_data = one.copy()

        detail_list = []
        # 兼容两种：2025‑11‑28  以及  3月30日
        pat_full_year = re.compile(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})")
        pat_md_cn = re.compile(r"(\d{1,2})月(\d{1,2})日")

        md_map = {}
        for raw_col in self.df.columns:
            col_origin = str(raw_col)
            # 清洗表头：换行、空格全部清除
            col_clean = re.sub(r"\s+|\n|\r", "", col_origin)
            # self.log(f"[表头调试] raw={repr(raw_col)} clean={repr(col_clean)}")

            key = None
            m1 = pat_full_year.search(col_clean)
            if m1:
                yyy = int(m1.group(1))
                mm = int(m1.group(2))
                dd = int(m1.group(3))
                key = f"{yyy:04d}-{mm:02d}-{dd:02d}"
            else:
                m2 = pat_md_cn.search(col_clean)
                if m2:
                    mm = int(m2.group(1))
                    dd = int(m2.group(2))
                    key = f"{mm:02d}-{dd:02d}"

            if key is None:
                continue
            if key not in md_map:
                md_map[key] = {"amount_col": None, "content_col": None}

            # 判断是金额列还是内容列
            if "订餐内容" in col_clean or "内容" in col_clean or "菜品" in col_clean:
                md_map[key]["content_col"] = raw_col
            else:
                md_map[key]["amount_col"] = raw_col

        # 遍历每一组月日，读取金额+订餐内容
        for md_key, info in md_map.items():
            amt_col = info["amount_col"]
            cnt_col = info["content_col"]
            if amt_col is None:
                continue
            try:
                raw_val = self.df.at[row_idx, amt_col]
                val = 0.0
                if pd.notna(raw_val):
                    s_val = str(raw_val).strip()
                    if s_val in ("没有订餐", "", "无"):
                        val = 0.0
                    else:
                        val = float(s_val)
                if abs(val) <= EPS:
                    continue

                content_text = "无菜品备注"
                if cnt_col is not None:
                    raw_cnt = self.df.at[row_idx, cnt_col]
                    if pd.notna(raw_cnt):
                        content_text = str(raw_cnt).strip()
                        if len(content_text) == 0:
                            content_text = "无菜品备注"

                detail_list.append({
                    "订餐日期": md_key,
                    "消费金额": round(val, 2),
                    "订餐内容": content_text
                })
            except Exception as e:
                self.log(f"解析 {md_key} 异常:{str(e)}")
                continue

        # 按月日排序
        detail_list.sort(key=lambda x: x["订餐日期"])
        self.current_detail = pd.DataFrame(detail_list)

        output_text = "========客户档案========\n"
        output_text += f"唯一ID：{one['唯一ID']}\n"
        output_text += f"电话：{one['电话']}\n"
        output_text += f"地址：{one['地址']}\n"
        output_text += f"订餐消费总金额：{one['订餐消费金额']:.2f}\n"
        output_text += f"已结金额：{one['已结']:.2f}\n"
        output_text += f"合计欠款：{one['合计欠款']:.2f}\n"
        output_text += f"Excel原始行号：{one['_excel_row']}\n"
        output_text += "\n-----有效订餐明细（无消费自动过滤）-----\n"
        if len(self.current_detail) == 0:
            output_text += "无订餐消费记录\n"
        else:
            for _, r in self.current_detail.iterrows():
                output_text += f"{r['订餐日期']} | {r['消费金额']:.2f}元 | {r['订餐内容']}\n"
        self.text_query.insert(tk.END, output_text)
        self.log(f"✅成功查询ID：{one['唯一ID']}，有效订餐 {len(self.current_detail)} 条")

    def export_customer_excel(self):
        if self.current_customer_data is None:
            messagebox.showinfo("提示", "请先查询一位客户！")
            return
        cust = self.current_customer_data
        detail = self.current_detail
        savepath = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=f"客户ID_{cust['唯一ID']}_明细.xlsx")
        if not savepath:
            return
        with pd.ExcelWriter(savepath, engine="openpyxl") as w:
            base_info = pd.DataFrame([{
                "唯一ID":cust["唯一ID"],
                "电话":cust["电话"],
                "地址":cust["地址"],
                "订餐消费总金额":cust["订餐消费金额"],
                "已结":cust["已结"],
                "合计欠款":cust["合计欠款"],
                "Excel原始行号":cust["_excel_row"]
            }])
            base_info.to_excel(w, sheet_name="客户档案", index=False)
            detail.to_excel(w, sheet_name="订餐明细", index=False)
        self.log(f"客户Excel导出完成")
        messagebox.showinfo("完成", "客户明细Excel已保存")

    def export_customer_image(self):
        if self.current_customer_data is None:
            messagebox.showinfo("提示", "请先查询一位客户！")
            return
        cust = self.current_customer_data
        detail = self.current_detail
        try:
            font = ImageFont.truetype("simhei.ttf", 16)
        except:
            font = ImageFont.load_default()
        lines = ["========客户档案========"]
        lines.append(f"唯一ID：{cust['唯一ID']}")
        lines.append(f"电话：{cust['电话']}")
        lines.append(f"地址：{cust['地址']}")
        lines.append(f"订餐消费总金额：{cust['订餐消费金额']:.2f}元")
        lines.append(f"已结金额：{cust['已结']:.2f}元")
        lines.append(f"合计欠款：{cust['合计欠款']:.2f}元")
        lines.append(f"Excel原始行号：{cust['_excel_row']}")
        lines.append("-----有效订餐明细-----")
        if len(detail) == 0:
            lines.append("无订餐消费记录")
        else:
            for _, r in detail.iterrows():
                lines.append(f"{r['订餐日期']} | {r['消费金额']:.2f}元 | {r['订餐内容']}")
        line_h = 28
        img_w = 900
        img_h = (len(lines)+4)*line_h
        img = Image.new("RGB", (img_w, img_h), "white")
        draw = ImageDraw.Draw(img)
        y = 12
        for t in lines:
            draw.text((18, y), t, font=font, fill=(0,0,0))
            y += line_h
        savepath = filedialog.asksaveasfilename(defaultextension=".png", initialfile=f"客户档案_{cust['唯一ID']}.png")
        if savepath:
            img.save(savepath)
            self.log(f"客户档案图片导出完成")
            messagebox.showinfo("完成", "图片保存成功")

if __name__ == "__main__":
    root = tk.Tk()
    root.geometry("1180x860")
    app = BillAnalyzerApp(root)
    root.mainloop()