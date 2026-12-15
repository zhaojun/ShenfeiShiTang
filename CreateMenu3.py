import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import os

DATE_RANGE = "9月7日 — 9月11日"

# ========================模板配色定义，可以新增模板========================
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
# ========================================================================

class MenuApp:
    def __init__(self, root):
        self.root = root
        self.root.title("餐车本周菜单生成器｜多模板")
        self.root.geometry("780x540")
        self.excel_path = tk.StringVar()
        self.df = None
        self.template_index = 0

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
        self.log("✅重构版：动态高度｜整体字体放大｜空分类自动隐藏｜修复全部已知问题")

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

    # 增强自动换行：纯按像素宽度分割，不再依赖“、”符号
    def wrap_text(self, draw, text, font, max_width):
        lines = []
        if not text:
            return lines
        words = text.replace("、", "  ").split()
        current_line = ""
        for w in words:
            test_line = (current_line + (" " if current_line else "") + w).strip()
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

    # 字体加载函数，跨平台兼容
    def get_font(self, size):
        try:
            return ImageFont.truetype("simhei.ttf", size)
        except:
            pass
        try:
            return ImageFont.truetype("NotoSansCJK-Regular.ttc", size)
        except:
            return ImageFont.load_default(size=size)

    # 公共函数：绘制双列菜品板块（单点/小菜/饮品共用）
    def draw_two_column_section(self, draw, y, title, df_data, font_name, font_price, line_height, tpl, W):
        if len(df_data) == 0:
            return y
        draw.text((60, y), f"▌{title}", font=self.font_col_header, fill=tpl["bar_color"])
        y += 48
        half = len(df_data) // 2 + 1
        left_list = df_data.iloc[:half]
        right_list = df_data.iloc[half:]
        x_left = 60
        x_right = W // 2 + 30
        yy_left = y
        yy_right = y
        for _, r in left_list.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_left, yy_left), name, font=font_name, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W // 2 - 40 - pw, yy_left), price, font=font_price, fill=tpl["price_red"])
            yy_left += line_height
        for _, r in right_list.iterrows():
            name = str(r["菜品名称"]).replace("‑", "-").replace("–", "-").replace("—", "-")
            price_val = float(r["价格"])
            price = f"¥{int(price_val) if price_val.is_integer() else price_val}"
            draw.text((x_right, yy_right), name, font=font_name, fill=tpl["text_normal"])
            bbox = draw.textbbox((0, 0), price, font=font_price)
            pw = bbox[2] - bbox[0]
            draw.text((W - 70 - pw, yy_right), price, font=font_price, fill=tpl["price_red"])
            yy_right += line_height
        y = max(yy_left, yy_right) + 20
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 30
        return y

    def draw_menu(self, save_path):
        tpl = TEMPLATE_LIST[self.template_index]
        W = 1450
        # 先给一个临时画布用于测量文字尺寸，后面再生成真实动态高度画布
        tmp_img = Image.new("RGB", (W, 2000), tpl["bg_color"])
        draw = ImageDraw.Draw(tmp_img)

        # =========整体字号全部调大=========
        font_main_title = self.get_font(66)
        font_sub_title = self.get_font(32)
        self.font_col_header = self.get_font(36)
        font_text = self.get_font(26)
        font_price = self.get_font(30)
        font_single_text = self.get_font(30)
        font_single_price = self.get_font(34)
        font_foot = self.get_font(26)

        y = 40
        draw.text((W // 2, y), "餐车本周菜单", font=font_main_title, fill=tpl["title_color"], anchor="mm")
        y += 76
        draw.text((W // 2, y), DATE_RANGE, font=font_sub_title, fill=tpl["title_color"], anchor="mm")
        y += 44
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 34

        # =========每日盒饭区域=========
        draw.text((60, y), "▌每日盒饭", font=self.font_col_header, fill=tpl["bar_color"])
        y += 54
        col_width = (W - 140) // 3
        col_x = [60, 60 + col_width, 60 + col_width * 2]
        box_prices = ["11元盒饭", "14元盒饭", "17元盒饭"]
        week_list = ["周一", "周二", "周三", "周四", "周五"]
        for idx, price_name in enumerate(box_prices):
            x0 = col_x[idx]
            draw.rectangle([x0, y, x0 + col_width - 12, y + 46], fill=tpl["bar_color"])
            draw.text((x0 + (col_width - 12) // 2, y + 23), price_name, font=self.font_col_header, fill=(255, 255, 255), anchor="mm")
        y += 56
        line_step = 68
        wrap_max = col_width - 60
        for w in week_list:
            for col_idx, price_name in enumerate(box_prices):
                x_pos = col_x[col_idx] + 12
                row_filter = self.df[(self.df["价位"] == price_name) & (self.df["星期"] == w)]
                content = ""
                if len(row_filter) > 0:
                    content = str(row_filter.iloc[0]["菜品内容"])
                full_text = f"{w}  {content}"
                lines = self.wrap_text(draw, full_text, font_text, wrap_max)
                yy = y
                for l in lines:
                    draw.text((x_pos, yy), l, font=font_text, fill=tpl["text_normal"])
                    yy += 32
            y += line_step

        y += 34
        draw.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 34

        # =========各双列板块，调用公共函数=========
        df_single = self.df[self.df["分类"] == "单点类"].copy()
        y = self.draw_two_column_section(draw, y, "单点菜品", df_single, font_single_text, font_single_price, 56, tpl, W)

        df_small = self.df[self.df["分类"] == "小菜类"].copy()
        y = self.draw_two_column_section(draw, y, "小菜类", df_small, font_text, font_price, 50, tpl, W)

        df_drink = self.df[self.df["分类"] == "饮品类"].copy()
        y = self.draw_two_column_section(draw, y, "饮品类", df_drink, font_text, font_price, 50, tpl, W)

        footer_height = 80
        total_canvas_height = int(y + footer_height)

        # 真正生成动态高度图片
        img = Image.new("RGB", (W, total_canvas_height), tpl["bg_color"])
        draw_real = ImageDraw.Draw(img)
        top_bar_h =12
        draw_real.rectangle([0, 0, W, top_bar_h], fill=tpl["bar_color"])
        draw_real.rectangle([0, total_canvas_height-top_bar_h, W, total_canvas_height], fill=tpl["bar_color"])

        # 重新实例化全部字体
        font_main_title = self.get_font(66)
        font_sub_title = self.get_font(32)
        self.font_col_header = self.get_font(36)
        font_text = self.get_font(26)
        font_price = self.get_font(30)
        font_single_text = self.get_font(30)
        font_single_price = self.get_font(34)
        font_foot = self.get_font(26)

        y = 40
        draw_real.text((W // 2, y), "餐车本周菜单", font=font_main_title, fill=tpl["title_color"], anchor="mm")
        y += 76
        draw_real.text((W // 2, y), DATE_RANGE, font=font_sub_title, fill=tpl["title_color"], anchor="mm")
        y += 44
        draw_real.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 34

        draw_real.text((60, y), "▌每日盒饭", font=self.font_col_header, fill=tpl["bar_color"])
        y += 54
        for idx, price_name in enumerate(box_prices):
            x0 = col_x[idx]
            draw_real.rectangle([x0, y, x0 + col_width - 12, y + 46], fill=tpl["bar_color"])
            draw_real.text((x0 + (col_width - 12) // 2, y + 23), price_name, font=self.font_col_header, fill=(255, 255, 255), anchor="mm")
        y += 56
        for w in week_list:
            for col_idx, price_name in enumerate(box_prices):
                x_pos = col_x[col_idx] + 12
                row_filter = self.df[(self.df["价位"] == price_name) & (self.df["星期"] == w)]
                content = ""
                if len(row_filter) > 0:
                    content = str(row_filter.iloc[0]["菜品内容"])
                full_text = f"{w}  {content}"
                lines = self.wrap_text(draw_real, full_text, font_text, wrap_max)
                yy = y
                for l in lines:
                    draw_real.text((x_pos, yy), l, font=font_text, fill=tpl["text_normal"])
                    yy += 32
            y += line_step
        y += 34
        draw_real.line((60, y, W - 60, y), fill=tpl["line_color"], width=2)
        y += 34

        y = self.draw_two_column_section(draw_real, y, "单点菜品", df_single, font_single_text, font_single_price, 56, tpl, W)
        y = self.draw_two_column_section(draw_real, y, "小菜类", df_small, font_text, font_price, 50, tpl, W)
        y = self.draw_two_column_section(draw_real, y, "饮品类", df_drink, font_text, font_price, 50, tpl, W)

        # 动态页脚位置
        draw_real.text((W // 2, y + 20), "— 欢迎订餐，感谢惠顾 —", font=font_foot, fill=tpl["foot_color"], anchor="mm")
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
            self.log(f"✅生成完成｜动态高度图片：{out_file}")
            messagebox.showinfo("完成", f"图片保存：{out_file}")
        except Exception as e:
            messagebox.showerror("错误", str(e))
            self.log(f"❌{e}")

if __name__ == "__main__":
    win = tk.Tk()
    app = MenuApp(win)
    win.mainloop()
