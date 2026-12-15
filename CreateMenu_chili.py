# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import os
import re

DATE_RANGE = "11月30日 — 12月4日"
CHILI_PNG_NAME = "chili.png"  #辣椒图标放在py同目录
TEMPLATE_LIST = [
    {
        "name": "模板A｜原版红棕风格",
        "bg_color": (252, 248, 238),
        "bar_color": (168, 32, 32),
        "title_color": (110, 40, 0),
        "text_normal": (40, 40, 40),
        "price_red": (180, 0, 0),
        "line_color": (160, 40, 40),
        "foot_color": (100, 70, 40)
    },
    {
        "name": "模板B｜简约白底",
        "bg_color": (255, 255, 255),
        "bar_color": (60, 60, 60),
        "title_color": (20, 20, 20),
        "text_normal": (30, 30, 30),
        "price_red": (170, 0, 0),
        "line_color": (80, 80, 80),
        "foot_color": (60, 60, 60)
    },
    {
        "name": "模板C｜淡绿清新",
        "bg_color": (242, 248, 242),
        "bar_color": (22, 100, 50),
        "title_color": (10, 60, 20),
        "text_normal": (30, 30, 30),
        "price_red": (160, 0, 0),
        "line_color": (30, 110, 55),
        "foot_color": (20, 70, 30)
    }
]
class MenuApp:
    def __init__(self, root):
        self.root = root
        self.root.title("餐车本周菜单生成器｜PNG辣椒图标")
        self.root.geometry("900x540")
        self.excel_path = tk.StringVar()
        self.df = None
        self.template_index = 0
        self.chili_sprite = None
        #加载辣椒png
        if os.path.exists(CHILI_PNG_NAME):
            try:
                self.chili_sprite = Image.open(CHILI_PNG_NAME).convert("RGBA")
                self.chili_sprite = self.chili_sprite.resize((38,38), Image.Resampling.LANCZOS)
            except Exception as e:
                self.log(f"⚠辣椒图片加载失败，降级圆点：{e}")
                self.chili_sprite = None
        else:
            self.log(f"⚠未找到 {CHILI_PNG_NAME}，降级圆点辣度标记")
        frame_top = tk.Frame(root)
        frame_top.pack(fill="x", padx=10, pady=6)
        tk.Label(frame_top, text="选择Excel文件").pack(side="left")
        tk.Entry(frame_top, textvariable=self.excel_path, width=62).pack(side="left", padx=5, pady=6)
        tk.Button(frame_top, text="浏览", command=self.select_excel).pack(side="left", padx=4)
        frame_tpl = tk.Frame(root)
        frame_tpl.pack(fill="x", padx=10, pady=2)
        tk.Label(frame_tpl, text="选择模板：").pack(side="left")
        self.tpl_var = tk.StringVar()
        tpl_names = [t["name"] for t in TEMPLATE_LIST]
        self.tpl_var.set(tpl_names[0])
        opt = tk.OptionMenu(frame_tpl, self.tpl_var, *tpl_names, command=self.on_template_sel)
        opt.config(width=38)
        opt.pack(side="left", padx=6)
        frame_btn = tk.Frame(root)
        frame_btn.pack(pady=10)
        tk.Button(frame_btn, text="读取Excel", command=self.load_excel).grid(row=0, column=0, padx=8)
        tk.Button(frame_btn, text="生成菜单图片", command=self.generate_menu).grid(row=0, column=1, padx=8)
        self.info_text = tk.Text(root, height=14, width=92)
        self.info_text.pack(padx=10, pady=4)
        self.log("✅把chili.png放到py同目录，启用辣椒图标；缺失则自动用红点")

    def parse_dish_list(self, content_str):
        """解析盒饭菜品字符串，返回 [(菜名,辣度), ...]"""
        if pd.isna(content_str) or not str(content_str).strip():
            return []
        raw_parts = str(content_str).split("、")
        dish_list = []
        pat = re.compile(r"(.*?)\*L(\d+)$")
        for p in raw_parts:
            p = p.strip()
            m = pat.match(p)
            if m:
                dish_name = m.group(1).strip()
                lv = int(m.group(2))
                lv = max(0, min(lv,3))
                dish_list.append((dish_name, lv))
            else:
                dish_list.append((p,0))
        return dish_list

    def draw_chili_sprite(self, target_img, x_start, y_center, level):
        """贴图辣椒；无图片降级红色圆点"""
        try:
            lv = int(float(level))
        except (ValueError, TypeError):
            lv = 0
        lv = max(0, min(lv, 3))
        if lv <= 0:
            return
        icon_gap = 10
        icon_h = 38
        offset_y = y_center - icon_h // 2
        if self.chili_sprite is not None:
            for i in range(lv):
                px = x_start + i * (icon_h + icon_gap)
                target_img.paste(self.chili_sprite, (px, int(offset_y)), mask=self.chili_sprite)
        else:
            draw = ImageDraw.Draw(target_img)
            dot_s = 14
            for i in range(lv):
                px = x_start + i * (dot_s + icon_gap)
                draw.ellipse((px, offset_y, px+dot_s, offset_y+dot_s), fill=(220,25,25))
    def on_template_sel(self, value):
        tpl_names = [t["name"] for t in TEMPLATE_LIST]
        self.template_index = tpl_names.index(value)
    def log(self, msg):
        self.info_text.insert(tk.END, msg + "\n")
        self.info_text.see(tk.END)
        self.root.update_idletasks()
    def select_excel(self):
        fp = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if fp:
            self.excel_path.set(fp)
    def load_excel(self):
        p = self.excel_path.get()
        if not os.path.exists(p):
            messagebox.showerror("错误", "请先选择Excel")
            return
        try:
            self.df = pd.read_excel(p)
            self.log(f"✅读取成功，共{len(self.df)}行")
            self.log(f"📋列名：{list(self.df.columns)}")
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            self.log(f"❌{e}")
    def wrap_text(self, draw, text, font, max_width):
        lines = []
        if not text:
            return lines
        words = text.split("、")
        current_line = ""
        for w in words:
            test_line = (current_line + ("、" if current_line else "") + w).strip()
            bbox = draw.textbbox((0, 0), test_line, font=font)
            w_test = bbox[2] - bbox[0]
            if w_test <= max_width:
                current_line = test_line
            else:
                if current_line:
                    lines.append(current_line)
                current_line = w
        if current_line:
            lines.append(current_line)
        return lines
    def draw_menu(self, save_path):
        tpl = TEMPLATE_LIST[self.template_index]
        W, H = 1450, 2000
        img = Image.new("RGB", (W, H), tpl["bg_color"])
        draw = ImageDraw.Draw(img)
        try:
            font_main_title = ImageFont.truetype("simhei.ttf", 66)
            font_sub_title = ImageFont.truetype("simhei.ttf", 32)
            font_col_header = ImageFont.truetype("simhei.ttf", 36)
            font_text = ImageFont.truetype("simhei.ttf", 32)
            font_price = ImageFont.truetype("simhei.ttf", 30)
            font_foot = ImageFont.truetype("simhei.ttf", 24)
        except Exception:
            font_main_title = ImageFont.load_default(size=66)
            font_sub_title = ImageFont.load_default(size=32)
            font_col_header = ImageFont.load_default(size=36)
            font_text = ImageFont.load_default(size=26)
            font_price = ImageFont.load_default(size=30)
            font_foot = ImageFont.load_default(size=24)
        draw.rectangle([0, 0, W, 12], fill=tpl["bar_color"])
        draw.rectangle([0, H - 12, W, H], fill=tpl["bar_color"])
        y = 40
        draw.text((W // 2, y), "餐车本周菜单", font=font_main_title, fill=tpl["title_color"], anchor="mm")
        y += 64
        draw.text((W // 2, y), DATE_RANGE, font=font_sub_title, fill=tpl["title_color"], anchor="mm")
        y += 32
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 22
        draw.text((60, y), "▌每日盒饭", font=font_col_header, fill=tpl["bar_color"])
        y += 42
        col_width = (W - 140) // 3
        col_x = [60, 60 + col_width, 60 + col_width * 2]
        box_prices = ["11元盒饭", "14元盒饭", "17元盒饭"]
        week_list = ["周一", "周二", "周三","周四", "周五"]
        for idx, price_name in enumerate(box_prices):
            x0 = col_x[idx]
            draw.rectangle([x0, y, x0 + col_width - 12, y + 42], fill=tpl["bar_color"])
            draw.text(
                (x0 + (col_width - 12) // 2, y + 21),
                price_name,
                font=font_col_header,
                fill=(255, 255, 255),
                anchor="mm",
            )
        y += 46
        wrap_max = col_width - 160
        line_gap = 30
        block_gap = 14
        col_current_y = [y, y, y]

        #盒饭渲染，单个菜品后绘制辣椒
        # 盒饭渲染：支持 | 强制换行，辣椒自动避让
        for w in week_list:
            for col_idx, price_name in enumerate(box_prices):
                x_pos = col_x[col_idx] + 12
                row_filter = self.df[(self.df["价位"] == price_name) & (self.df["星期"] == w)]
                content = ""
                if len(row_filter) > 0:
                    content = str(row_filter.iloc[0]["菜品内容"])

                # 先按 | 拆成多个显示行
                raw_lines = str(content).split("|") if "|" in str(content) else [str(content)]

                yy = col_current_y[col_idx]
                current_x = x_pos
                is_first_line = True

                for raw_line in raw_lines:
                    raw_line = raw_line.strip()
                    if not raw_line:
                        continue

                    dish_items = self.parse_dish_list(raw_line)

                    # 每行开头：第一行显示“周一 ”，后续行缩进但不重复显示星期
                    if is_first_line:
                        week_prefix = f"{w}  "
                        draw.text((current_x, yy), week_prefix, font=font_text, fill=tpl["text_normal"])
                        # 固定给“周一 ”这类星期前缀留足宽度，避免和菜名重叠
                        current_x += 42
                        is_first_line = False
                    else:
                        # 非首行缩进两个字的位置，保证整齐
                        current_x = x_pos + 42

                    for di, (dish_name, spicy_lv) in enumerate(dish_items):
                        text_to_draw = dish_name
                        if di != len(dish_items) - 1:
                            text_to_draw += "、"

                        bbox_dish = draw.textbbox((0, 0), text_to_draw, font=font_text)
                        dish_w = bbox_dish[2] - bbox_dish[0]

                        # 辣椒预留宽度：最多3个辣椒，约120px
                        chili_reserve = 120

                        # 判断是否需要换行：文字宽度 + 辣椒预留宽度超过本行上限就换行
                        if (current_x + dish_w + chili_reserve) > (x_pos + wrap_max):
                            yy += line_gap
                            current_x = x_pos + 24
                            is_first_line = False

                        # 先画菜名
                        draw.text((current_x, yy), text_to_draw, font=font_text, fill=tpl["text_normal"])

                        # 辣椒紧跟菜名后面
                        chili_draw_x = current_x + dish_w + 6
                        self.draw_chili_sprite(img, chili_draw_x, yy + 16, spicy_lv)

                        # 菜名宽度 + 辣椒最大宽度 + 间距
                        current_x += dish_w + chili_reserve + 6

                col_current_y[col_idx] = yy + block_gap

        y = max(col_current_y) + 8
        y += 22
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 22
        draw.text((60, y), "▌单点菜品", font=font_col_header, fill=tpl["bar_color"])
        y += 42
        df_single = self.df[self.df["分类"] == "单点类"].copy()
        half = len(df_single) // 2 + 1
        left_list = df_single.iloc[:half]
        right_list = df_single.iloc[half:]
        x_left = 60
        x_right = W // 2 + 30
        yy_left = y
        yy_right = y
        for _, r in left_list.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            spicy_lv = r.get("辣度",0)
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_left, yy_left), name, font=font_text, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W // 2 - 40 - pw, yy_left), price, font=font_price, fill=tpl["price_red"])
            name_bbox = draw.textbbox((0,0), name, font=font_text)
            name_w = name_bbox[2]-name_bbox[0]
            dot_x = x_left + name_w + 10
            self.draw_chili_sprite(img, dot_x, yy_left+12, spicy_lv)
            yy_left += 42
        for _, r in right_list.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            spicy_lv = r.get("辣度",0)
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_right, yy_right), name, font=font_text, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W - 70 - pw, yy_right), price, font=font_price, fill=tpl["price_red"])
            name_bbox = draw.textbbox((0,0), name, font=font_text)
            name_w = name_bbox[2]-name_bbox[0]
            dot_x = x_right + name_w +10
            self.draw_chili_sprite(img, dot_x, yy_right+12, spicy_lv)
            yy_right += 42
        y = max(yy_left, yy_right) + 14
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 22
        draw.text((60, y), "▌小菜类", font=font_col_header, fill=tpl["bar_color"])
        y += 42
        df_small = self.df[self.df["分类"] == "小菜类"].copy()
        half_s = len(df_small) // 2 + 1
        left_s = df_small.iloc[:half_s]
        right_s = df_small.iloc[half_s:]
        yy_ls = y
        yy_rs = y
        for _, r in left_s.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            spicy_lv = r.get("辣度",0)
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_left, yy_ls), name, font=font_text, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W // 2 - 40 - pw, yy_ls), price, font=font_price, fill=tpl["price_red"])
            name_bbox = draw.textbbox((0,0), name, font=font_text)
            name_w = name_bbox[2]-name_bbox[0]
            dot_x = x_left + name_w + 10
            self.draw_chili_sprite(img, dot_x, yy_ls+12, spicy_lv)
            yy_ls += 42
        for _, r in right_s.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            spicy_lv = r.get("辣度",0)
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_right, yy_rs), name, font=font_text, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W - 70 - pw, yy_rs), price, font=font_price, fill=tpl["price_red"])
            name_bbox = draw.textbbox((0,0), name, font=font_text)
            name_w = name_bbox[2]-name_bbox[0]
            dot_x = x_right + name_w +10
            self.draw_chili_sprite(img, dot_x, yy_rs+12, spicy_lv)
            yy_rs += 42
        y = max(yy_ls, yy_rs) + 14
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 22
        draw.text((60, y), "▌饮品类", font=font_col_header, fill=tpl["bar_color"])
        y += 42
        df_drink = self.df[self.df["分类"] == "饮品类"].copy()
        half_d = len(df_drink) // 2 + 1
        left_d = df_drink.iloc[:half_d]
        right_d = df_drink.iloc[half_d:]
        yy_ld = y
        yy_rd = y
        for _, r in left_d.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            spicy_lv = r.get("辣度",0)
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_left, yy_ld), name, font=font_text, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W // 2 - 40 - pw, yy_ld), price, font=font_price, fill=tpl["price_red"])
            name_bbox = draw.textbbox((0,0), name, font=font_text)
            name_w = name_bbox[2]-name_bbox[0]
            dot_x = x_left + name_w +10
            self.draw_chili_sprite(img, dot_x, yy_ld+12, spicy_lv)
            yy_ld += 42
        for _, r in right_d.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            spicy_lv = r.get("辣度",0)
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_right, yy_rd), name, font=font_text, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W - 70 - pw, yy_rd), price, font=font_price, fill=tpl["price_red"])
            name_bbox = draw.textbbox((0,0), name, font=font_text)
            name_w = name_bbox[2]-name_bbox[0]
            dot_x = x_right + name_w +10
            self.draw_chili_sprite(img, dot_x, yy_rd+12, spicy_lv)
            yy_rd += 42
        #底部说明文字
        foot_y = H - 70
        note_text = "🌶辣度：1个=微辣｜2个=中辣｜3个=特辣"
        draw.text((W//2, foot_y), note_text, font=font_foot, fill=tpl["foot_color"], anchor="mm")
        draw.text((W // 2, H - 35), "— 欢迎订餐，感谢惠顾 —", font=font_foot, fill=tpl["foot_color"], anchor="mm")
        img.save(save_path)
        return save_path
    def generate_menu(self):
        if self.df is None:
            messagebox.showwarning("提示", "请先读取Excel")
            return
        out_dir = "菜单输出"
        os.makedirs(out_dir, exist_ok=True)
        out_file = os.path.join(out_dir, "本周菜单_多模板.png")
        try:
            self.draw_menu(out_file)
            self.log(f"✅生成完成：{out_file}")
            messagebox.showinfo("完成", f"图片保存：{out_file}")
        except Exception as e:
            messagebox.showerror("错误", str(e))
            self.log(f"❌{e}")

if __name__ == "__main__":
    win = tk.Tk()
    app = MenuApp(win)
    win.mainloop()
