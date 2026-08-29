import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import os

def generate_food_menu(excel_path, output_img="餐车熟食菜单.png", title="餐车熟食"):
    df = pd.read_excel(excel_path, sheet_name="Sheet1")
    df_on = df[df["是否上架"] == "是"].copy()

    item_list = []
    for _, row in df_on.iterrows():
        name = str(row["名称"]).strip()
        price = str(row["价格"]).strip()
        unit = str(row["单位"]).strip()
        item_list.append({"name": name, "price": f"{price}/{unit}"})

    if len(item_list) == 0:
        print("⚠️没有上架商品！检查Excel【是否上架】列是否填写“是”")
        return

    # 布局参数
    col_num = 2
    row_gap = 44
    col_width = 440
    margin_top = 70
    margin_left = 40
    font_size_title = 38
    font_size_text = 23
    name_area_width = 230
    box_size = 16        # 空心方框大小
    box_gap = 8          # 方框和文字间距

    total_rows = (len(item_list) + col_num - 1) // col_num
    img_width = margin_left * 2 + col_width * col_num
    img_height = margin_top * 2 + total_rows * row_gap

    bg_color = (255, 253, 245)
    text_color = (30, 30, 30)
    title_color = (185, 15, 15)
    box_line_color = (100,100,100)
    img = Image.new("RGB", (img_width, img_height), bg_color)
    draw = ImageDraw.Draw(img)

    local_font_path = os.path.join(os.getcwd(), "simhei.ttf")
    if not os.path.exists(local_font_path):
        print(f"错误：当前文件夹缺少 simhei.ttf！请把黑体字体复制到 {os.getcwd()}")
        return

    font_title = ImageFont.truetype(local_font_path, font_size_title)
    font_text = ImageFont.truetype(local_font_path, font_size_text)
    print(f"✅字体加载成功：{local_font_path}")

    # ==========修复标题居中==========
    bbox_title = draw.textbbox((0,0), title, font=font_title)
    title_w = bbox_title[2] - bbox_title[0]
    draw.text(((img_width - title_w)/2, 20), title, font=font_title, fill=title_color)

    # 绘制两列：空心方框(图形) +菜名左对齐 +价格右对齐
    for idx, item in enumerate(item_list):
        col = idx // total_rows
        row = idx % total_rows
        base_x = margin_left + col * col_width
        y = margin_top + row * row_gap

        # 绘制空心方框（绘图画矩形，不是字符□，彻底解决乱码方框）
        box_x1 = base_x
        box_y1 = y + 3
        box_x2 = box_x1 + box_size
        box_y2 = box_y1 + box_size
        draw.rectangle([box_x1, box_y1, box_x2, box_y2], outline=box_line_color, width=1)

        text_start_x = box_x2 + box_gap
        # 菜名
        draw.text((text_start_x, y), item["name"], font=font_text, fill=text_color)
        # 价格右对齐
        price_text = item["price"]
        bbox_price = draw.textbbox((0,0), price_text, font=font_text)
        price_w = bbox_price[2] - bbox_price[0]
        price_x = base_x + name_area_width - price_w
        draw.text((price_x, y), price_text, font=font_text, fill=text_color)

    img.save(output_img)
    print(f"✅菜单生成完成：{os.path.abspath(output_img)}，上架商品 {len(item_list)} 个")


if __name__ == "__main__":
    generate_food_menu("熟食价格表.xlsx")
