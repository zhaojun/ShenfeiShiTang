import os
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image, ImageDraw, ImageFont
import pandas as pd

# ===================== 配置区，可自行修改 =====================
CANVAS_WIDTH = 800          # 输出图片宽度
CANVAS_HEIGHT = 1200        # 输出图片高度
MARGIN = 40                 # 边距
IMG_SIZE = 70               # 菜品图片大小(正方形)
IMG_GAP = 12                # 图片和文字间距
LINE_HEIGHT = 45            # 每行菜品行高
TITLE_FONT_SIZE = 36        # 标题字号
TEXT_FONT_SIZE = 24         # 菜品文字字号
PRICE_FONT_SIZE = 24        # 价格字号
IMG_FOLDER = "imgs"         # 菜品图片文件夹名称
OUTPUT_NAME = "menu_output.png"

# 字体处理：优先读取同目录simhei.ttf，没有则回退系统黑体
def get_font(font_size):
    try:
        if os.path.exists("simhei.ttf"):
            return ImageFont.truetype("simhei.ttf", font_size)
        else:
            return ImageFont.truetype("simhei.ttf", font_size)
    except Exception:
        return ImageFont.load_default(size=font_size)

# 绘制菜品图片，等比例缩放居中，出错不崩溃
def draw_food_image(draw, img_path, x, y, box_w, box_h):
    try:
        im = Image.open(img_path).convert("RGBA")
        im.thumbnail((box_w, box_h), Image.Resampling.LANCZOS)
        ox = x + (box_w - im.width) // 2
        oy = y + (box_h - im.height) // 2
        draw._image.paste(im, (ox, oy), mask=im if im.mode == "RGBA" else None)
        return True
    except Exception:
        return False

def generate_menu(excel_path):
    # 读取excel，列：菜品名称,价格,图片文件名
    df = pd.read_excel(excel_path, usecols=["菜品名称", "价格", "图片文件名"])
    df = df.fillna("")

    # 创建画布 白色背景
    img = Image.new("RGB", (CANVAS_WIDTH, CANVAS_HEIGHT), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)

    font_title = get_font(TITLE_FONT_SIZE)
    font_text = get_font(TEXT_FONT_SIZE)
    font_price = get_font(PRICE_FONT_SIZE)

    # 绘制标题
    title = "菜单"
    draw.text((CANVAS_WIDTH//2, MARGIN), title, font=font_title, fill=(0,0,0), anchor="mt")

    y = MARGIN + 80
    start_x = MARGIN
    end_x = CANVAS_WIDTH - MARGIN

    for _, row in df.iterrows():
        dish_name = str(row["菜品名称"]).strip()
        price = str(row["价格"]).strip()
        pic_name = str(row["图片文件名"]).strip()

        pic_full_path = ""
        has_pic = False
        if pic_name != "":
            pic_full_path = os.path.join(IMG_FOLDER, pic_name)
            if os.path.exists(pic_full_path):
                has_pic = True

        # 绘制图片
        if has_pic:
            draw_food_image(draw, pic_full_path, start_x, y, IMG_SIZE, IMG_SIZE)
            text_start_x = start_x + IMG_SIZE + IMG_GAP
        else:
            text_start_x = start_x

        # 菜品名称
        draw.text((text_start_x, y + 5), dish_name, font=font_text, fill=(0,0,0))
        # 价格靠右
        price_bbox = draw.textbbox((0,0), price, font=font_price)
        price_w = price_bbox[2] - price_bbox[0]
        draw.text((end_x - price_w, y +5), price, font=font_price, fill=(180,0,0))

        y += LINE_HEIGHT
        # 简单防越界，画布满了停止
        if y + LINE_HEIGHT > CANVAS_HEIGHT - MARGIN:
            break

    output_file = os.path.join(os.path.dirname(excel_path), OUTPUT_NAME)
    img.save(output_file)
    return output_file

def main():
    root = tk.Tk()
    root.withdraw()
    excel_file = filedialog.askopenfilename(
        title="选择菜单Excel文件",
        filetypes=[("Excel文件","*.xlsx"),("所有文件","*.*")]
    )
    if not excel_file:
        return
    try:
        out = generate_menu(excel_file)
        messagebox.showinfo("完成", f"菜单图片生成成功！\n{out}")
    except Exception as e:
        messagebox.showerror("错误", f"生成失败：{str(e)}")

if __name__ == "__main__":
    main()
