from pathlib import Path
from PIL import Image, ImageDraw, ImageFont


WIDTH = 1080
HEIGHT = 1920
MARGIN = 56

BASE_DIR = Path(r"c:\Users\jg\Desktop\地质评估报告")
DESKTOP_DIR = Path(r"c:\Users\jg\Desktop")
QR_PATH = Path(r"c:\Users\jg\Desktop\所需表格案例\1900995a132b57e716922fc8d00c15f0.jpg")
PDF_PATH = DESKTOP_DIR / "地质评估报告智能生成系统海报_9x16.pdf"
PNG_PATH = DESKTOP_DIR / "地质评估报告智能生成系统海报_9x16.png"


def load_font(name, size):
    font_candidates = [
        Path(r"c:\Windows\Fonts") / name,
        Path(r"c:\Windows\Fonts\msyh.ttc"),
        Path(r"c:\Windows\Fonts\msyhbd.ttc"),
        Path(r"c:\Windows\Fonts\simhei.ttf"),
        Path(r"c:\Windows\Fonts\simsun.ttc"),
    ]
    for font_path in font_candidates:
        if font_path.exists():
            try:
                return ImageFont.truetype(str(font_path), size=size)
            except Exception:
                continue
    return ImageFont.load_default()


FONT_REGULAR = load_font("msyh.ttc", 28)
FONT_SMALL = load_font("msyh.ttc", 22)
FONT_TAG = load_font("msyh.ttc", 24)
FONT_H1 = load_font("msyhbd.ttc", 68)
FONT_H2 = load_font("msyhbd.ttc", 36)
FONT_TITLE = load_font("msyhbd.ttc", 48)
FONT_PHONE = load_font("msyhbd.ttc", 56)


def draw_vertical_gradient(draw, width, height, top_color, mid_color, split_y, bottom_color):
    for y in range(height):
        if y <= split_y:
            ratio = y / max(1, split_y)
            color = tuple(int(top_color[i] + (mid_color[i] - top_color[i]) * ratio) for i in range(3))
        else:
            ratio = (y - split_y) / max(1, height - split_y)
            color = tuple(int(mid_color[i] + (bottom_color[i] - mid_color[i]) * ratio) for i in range(3))
        draw.line((0, y, width, y), fill=color)


def wrap_text(draw, text, font, max_width):
    lines = []
    current = ""
    for char in text:
        test = current + char
        bbox = draw.textbbox((0, 0), test, font=font)
        if bbox[2] - bbox[0] <= max_width or not current:
            current = test
        else:
            lines.append(current)
            current = char
    if current:
        lines.append(current)
    return lines


def draw_multiline(draw, text, font, fill, x, y, max_width, line_gap=10):
    lines = []
    for paragraph in text.split("\n"):
        wrapped = wrap_text(draw, paragraph, font, max_width) if paragraph else [""]
        lines.extend(wrapped)
    current_y = y
    for line in lines:
        draw.text((x, current_y), line, font=font, fill=fill)
        bbox = draw.textbbox((x, current_y), line or " ", font=font)
        current_y += (bbox[3] - bbox[1]) + line_gap
    return current_y


def draw_bullet_list(draw, items, font, fill, x, y, max_width, bullet_indent=34, line_gap=10, item_gap=12):
    current_y = y
    for item in items:
        lines = wrap_text(draw, item, font, max_width - bullet_indent)
        for idx, line in enumerate(lines):
            prefix = "• " if idx == 0 else "  "
            draw.text((x, current_y), prefix, font=font, fill=fill)
            draw.text((x + bullet_indent, current_y), line, font=font, fill=fill)
            bbox = draw.textbbox((x, current_y), line or " ", font=font)
            current_y += (bbox[3] - bbox[1]) + line_gap
        current_y += item_gap
    return current_y


def rounded_box(draw, xy, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def main():
    image = Image.new("RGB", (WIDTH, HEIGHT), "white")
    draw = ImageDraw.Draw(image)

    draw_vertical_gradient(
        draw,
        WIDTH,
        HEIGHT,
        top_color=(11, 58, 110),
        mid_color=(15, 91, 155),
        split_y=430,
        bottom_color=(247, 251, 255),
    )

    # Hero
    hero_tag = "智能评估  自动成稿  规范输出"
    tag_bbox = draw.textbbox((0, 0), hero_tag, font=FONT_TAG)
    tag_padding_x = 24
    tag_box = (
        MARGIN,
        72,
        MARGIN + (tag_bbox[2] - tag_bbox[0]) + tag_padding_x * 2,
        126,
    )
    rounded_box(draw, tag_box, radius=24, fill=None, outline=(255, 255, 255), width=2)
    draw.text((MARGIN + tag_padding_x, 84), hero_tag, font=FONT_TAG, fill="white")

    draw_multiline(
        draw,
        "地质灾害危险性评估报告\n智能生成系统",
        FONT_H1,
        "white",
        MARGIN,
        158,
        WIDTH - MARGIN * 2 - 40,
        line_gap=12,
    )

    subtitle = (
        "适用于水库枢纽工程、河道治理工程、引供水工程、"
        "建设项目地灾评估、报告标准化编制等场景。"
    )
    draw_multiline(
        draw,
        subtitle,
        FONT_REGULAR,
        (236, 244, 255),
        MARGIN,
        360,
        WIDTH - MARGIN * 2 - 30,
        line_gap=10,
    )

    # Cards
    card_top = 500
    card_gap = 28
    card_width = (WIDTH - MARGIN * 2 - card_gap) // 2
    card_height = 500
    left_card = (MARGIN, card_top, MARGIN + card_width, card_top + card_height)
    right_card = (MARGIN + card_width + card_gap, card_top, WIDTH - MARGIN, card_top + card_height)
    rounded_box(draw, left_card, radius=32, fill="white", outline=(220, 232, 245), width=2)
    rounded_box(draw, right_card, radius=32, fill="white", outline=(220, 232, 245), width=2)

    draw.text((left_card[0] + 28, left_card[1] + 24), "主要功能", font=FONT_TITLE, fill=(12, 79, 138))
    draw_bullet_list(
        draw,
        [
            "一键生成完整地质灾害危险性评估报告",
            "自动判定复杂程度、评估级别、危险性和场地适宜性",
            "自动生成工程概况、工作量、评估范围等常用表格",
            "自动生成真实目录、页码与规范章节结构",
            "支持 Word / PDF 双格式导出",
        ],
        FONT_REGULAR,
        (32, 54, 82),
        left_card[0] + 26,
        left_card[1] + 94,
        card_width - 52,
    )

    draw.text((right_card[0] + 28, right_card[1] + 24), "系统优势", font=FONT_TITLE, fill=(12, 79, 138))
    draw_bullet_list(
        draw,
        [
            "前端填写数据优先，确保内容与客户资料一致",
            "自动清理重复内容、提示词残留和格式问题",
            "自动对齐标准案例表达方式与目录结构",
            "减少重复写作和人工排版成本",
            "让成果更规范、更完整、更接近正式报告",
        ],
        FONT_REGULAR,
        (32, 54, 82),
        right_card[0] + 26,
        right_card[1] + 94,
        card_width - 52,
    )

    # Applicable section
    sec_top = 1040
    sec_box = (MARGIN, sec_top, WIDTH - MARGIN, 1370)
    rounded_box(draw, sec_box, radius=32, fill="white", outline=(220, 232, 245), width=2)
    draw.text((sec_box[0] + 28, sec_box[1] + 24), "适用项目", font=FONT_TITLE, fill=(12, 79, 138))

    chips = [
        "水库枢纽工程",
        "河道治理工程",
        "引供水工程",
        "建设项目地灾评估",
        "报告标准化编制",
    ]
    chip_x = sec_box[0] + 28
    chip_y = sec_box[1] + 96
    for chip in chips:
        bbox = draw.textbbox((0, 0), chip, font=FONT_SMALL)
        chip_w = (bbox[2] - bbox[0]) + 42
        chip_h = 52
        if chip_x + chip_w > sec_box[2] - 28:
            chip_x = sec_box[0] + 28
            chip_y += 70
        rounded_box(draw, (chip_x, chip_y, chip_x + chip_w, chip_y + chip_h), radius=26, fill=(234, 244, 255))
        draw.text((chip_x + 20, chip_y + 12), chip, font=FONT_SMALL, fill=(13, 79, 137))
        chip_x += chip_w + 16

    draw_multiline(
        draw,
        "规范生成报告内容，自动排版导出，快速提升评估报告编制效率。",
        FONT_REGULAR,
        (49, 80, 111),
        sec_box[0] + 28,
        sec_box[1] + 220,
        sec_box[2] - sec_box[0] - 56,
        line_gap=12,
    )

    # Footer
    footer_top = 1420
    footer_box = (MARGIN, footer_top, WIDTH - MARGIN, HEIGHT - 56)
    rounded_box(draw, footer_box, radius=32, fill="white", outline=(220, 232, 245), width=2)

    draw.text((footer_box[0] + 28, footer_box[1] + 28), "扫码了解系统 / 预约演示", font=FONT_TITLE, fill=(12, 79, 138))
    draw_multiline(
        draw,
        "适用于地质灾害危险性评估报告的智能编制与成果输出",
        FONT_REGULAR,
        (32, 54, 82),
        footer_box[0] + 28,
        footer_box[1] + 108,
        430,
        line_gap=10,
    )
    draw.text((footer_box[0] + 28, footer_box[1] + 204), "联系电话", font=FONT_H2, fill=(49, 80, 111))
    draw.text((footer_box[0] + 28, footer_box[1] + 260), "佟经理 13582826331", font=FONT_PHONE, fill=(230, 120, 23))

    qr = Image.open(QR_PATH).convert("RGB")
    qr = qr.resize((250, 250))
    qr_bg_x = footer_box[2] - 310
    qr_bg_y = footer_box[1] + 42
    rounded_box(draw, (qr_bg_x, qr_bg_y, qr_bg_x + 274, qr_bg_y + 274), radius=24, fill="white", outline=(230, 236, 244), width=2)
    image.paste(qr, (qr_bg_x + 12, qr_bg_y + 12))
    draw.text((qr_bg_x + 54, qr_bg_y + 286), "微信扫码咨询", font=FONT_SMALL, fill=(77, 101, 128))

    image.save(PNG_PATH, "PNG")
    image.save(PDF_PATH, "PDF", resolution=300.0)

    print(PNG_PATH)
    print(PDF_PATH)


if __name__ == "__main__":
    main()
