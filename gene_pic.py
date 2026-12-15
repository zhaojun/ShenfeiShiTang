import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import os

def generate_food_menu(excel_path, output_img="鲜肉价格表.png", title="餐车熟食价格"):
    df = pd.read_excel(excel_path, sheet_name="Sheet1")
    df_on = df[df['是否上架'].str.strip() == '是'].copy()
    print("筛选后上架总条数：", len(df_on))
    print(df_on[['名称', '类别']].to_string())

    # 判断Excel里是否有"新品"列（防止老表没这一列时报错）
    has_new_col = "新品" in df_on.columns

    item_list = []
    for _, row in df_on.iterrows():
        name = str(row["名称"]).strip()
        price = str(row["价格"]).strip()
        unit = str(row["单位"]).strip()
        # 新品判断：该商品在【新品】列填"是"即视为新品
        is_new = False
        if has_new_col and pd.notna(row.get("新品")):
            is_new = str(row["新品"]).strip() == "是"
        item_list.append({"name": name, "price": f"{price}/{unit}", "is_new": is_new})

    if len(item_list) == 0:
        print("⚠️没有上架商品！检查Excel【是否上架】列是否填写“是”")
        return

    # 布局参数
    col_num = 2
    row_gap = 57
    col_width = 572
    margin_top = 91
    margin_left = 52
    font_size_title = 49
    font_size_text = 30
    name_area_width = 403
    box_size = 21
    box_gap = 8
    # 新品角标样式
    font_size_badge = 20
    badge_color = (200, 30, 30)
    badge_text_color = (255, 255, 255)
    badge_pad_x = 4
    badge_pad_y = 2
    badge_gap = 6        # 角标与菜名的间距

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
    font_badge = ImageFont.truetype(local_font_path, font_size_badge)
    print(f"✅字体加载成功：{local_font_path}")

    # ==========修复标题居中==========
    bbox_title = draw.textbbox((0,0), title, font=font_title)
    title_w = bbox_title[2] - bbox_title[0]
    draw.text(((img_width - title_w)/2, 20), title, font=font_title, fill=title_color)

    # 绘制两列：空心方框(图形) +菜名左对齐 +【新品上市】角标 +价格右对齐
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

        # 新品上市角标：红色圆角小标签，跟在菜名后面
        if item["is_new"]:
            name_w = draw.textlength(item["name"], font=font_text)
            badge_text = "新品上市"
            bbox_badge = draw.textbbox((0,0), badge_text, font=font_badge)
            btw = bbox_badge[2] - bbox_badge[0]
            bth = bbox_badge[3] - bbox_badge[1]
            bw = btw + badge_pad_x * 2
            bh = bth + badge_pad_y * 2
            bx1 = text_start_x + name_w + badge_gap
            by1 = y + 2
            draw.rounded_rectangle([bx1, by1, bx1+bw, by1+bh], radius=bh//2, fill=badge_color)
            draw.text((bx1+badge_pad_x, by1+badge_pad_y - bbox_badge[1]),
                      badge_text, font=font_badge, fill=badge_text_color)

        # 价格右对齐
        price_text = item["price"]
        bbox_price = draw.textbbox((0,0), price_text, font=font_text)
        price_w = bbox_price[2] - bbox_price[0]
        price_x = base_x + name_area_width - price_w
        draw.text((price_x, y), price_text, font=font_text, fill=text_color)

    img.save(output_img)
    print(f"✅菜单生成完成：{os.path.abspath(output_img)}，上架商品 {len(item_list)} 个，其中新品 {sum(1 for i in item_list if i['is_new'])} 个")


if __name__ == "__main__":
    generate_food_menu(r"C:\Users\admin\Desktop\鲜肉价格表.xlsx")
