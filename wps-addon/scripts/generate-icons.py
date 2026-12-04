"""生成公文助手新增的 32px 单色蓝图标。

用法：在 wps-addon 目录执行  python scripts/generate-icons.py
所有图标按 24x24 网格绘制，先放大到 256px 再降采样，保证边缘平滑。
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "images" / "icons"

SIZE = 32
SUPER = 8
CANVAS = SIZE * SUPER
GRID = 24
S = CANVAS / GRID
BLUE = (31, 95, 191)
STROKE = round(2 * S)
THIN = round(1.6 * S)

CN_FONT = "C:\\Windows\\Fonts\\msyh.ttc"
EN_FONT = "C:\\Windows\\Fonts\\arialbd.ttf"


def px(value):
    return value * S


def new_canvas():
    return Image.new("RGBA", (CANVAS, CANVAS), (0, 0, 0, 0))


def stroke(draw, points, width=STROKE):
    scaled = [(px(x), px(y)) for x, y in points]
    draw.line(scaled, fill=BLUE, width=width, joint="curve")
    radius = width / 2
    for x, y in (scaled[0], scaled[-1]):
        draw.ellipse([x - radius, y - radius, x + radius, y + radius], fill=BLUE)


def rrect(draw, box, radius, width=STROKE):
    draw.rounded_rectangle(
        [px(box[0]), px(box[1]), px(box[2]), px(box[3])],
        radius=px(radius),
        outline=BLUE,
        width=width,
    )


def dot(draw, cx, cy, radius):
    r = px(radius)
    x, y = px(cx), px(cy)
    draw.ellipse([x - r, y - r, x + r, y + r], fill=BLUE)


def dashed(draw, p1, p2, dash=2.0, gap=1.5, width=THIN):
    x1, y1 = p1
    x2, y2 = p2
    length = ((x2 - x1) ** 2 + (y2 - y1) ** 2) ** 0.5
    if length == 0:
        return
    ux, uy = (x2 - x1) / length, (y2 - y1) / length
    pos = 0.0
    while pos < length:
        end = min(pos + dash, length)
        stroke(draw, [
            (x1 + ux * pos, y1 + uy * pos),
            (x1 + ux * end, y1 + uy * end),
        ], width=width)
        pos = end + gap


def text(draw, content, cx, cy, size, font_path=CN_FONT):
    font = ImageFont.truetype(font_path, round(size * S))
    draw.text((px(cx), px(cy)), content, font=font, fill=BLUE, anchor="mm")


def page_outline(draw, fold=False):
    if fold:
        stroke(draw, [(6, 2), (14, 2), (18, 6), (18, 22), (6, 22), (6, 2)])
        stroke(draw, [(14, 2), (14, 6), (18, 6)])
    else:
        rrect(draw, (5, 2, 19, 22), 2)


def draw_font_hei(draw):
    text(draw, "黑", 12, 12.5, 18)


def draw_font_kai(draw):
    text(draw, "楷", 12, 12.5, 18)


def draw_font_fang(draw):
    text(draw, "仿", 12, 12.5, 18)


def draw_page_number_center(draw):
    page_outline(draw, fold=True)
    text(draw, "1", 12, 18.2, 8.5, EN_FONT)


def draw_page_number_right(draw):
    page_outline(draw, fold=True)
    text(draw, "1", 15.5, 18.2, 8.5, EN_FONT)


def draw_page_number_outside(draw):
    page_outline(draw, fold=True)
    text(draw, "1", 8.5, 18.2, 7.5, EN_FONT)
    text(draw, "1", 15.5, 18.2, 7.5, EN_FONT)


def draw_file_pdf(draw):
    page_outline(draw, fold=True)
    text(draw, "P", 12.5, 15.5, 11, EN_FONT)


def draw_file_plus(draw):
    page_outline(draw, fold=True)
    stroke(draw, [(12, 12), (12, 19)])
    stroke(draw, [(8.5, 15.5), (15.5, 15.5)])


def draw_header_minus(draw):
    page_outline(draw)
    stroke(draw, [(5, 7), (19, 7)], width=THIN)
    stroke(draw, [(8, 4.5), (16, 4.5)], width=round(2.4 * S))


def draw_footer_minus(draw):
    page_outline(draw)
    stroke(draw, [(5, 17), (19, 17)], width=THIN)
    stroke(draw, [(8, 19.5), (16, 19.5)], width=round(2.4 * S))


def draw_table_minus(draw):
    rrect(draw, (3, 5, 21, 19), 2)
    stroke(draw, [(12, 5), (12, 19)], width=THIN)
    stroke(draw, [(3, 12), (21, 12)], width=THIN)
    stroke(draw, [(14.5, 15.5), (18.5, 15.5)], width=round(2.4 * S))


def draw_space_cn(draw):
    text(draw, "中", 6.2, 12.5, 10)
    text(draw, "A", 18.6, 12.5, 12, EN_FONT)


def draw_brackets_six(draw):
    stroke(draw, [(9, 3), (6.5, 5.5), (6.5, 18.5), (9, 21)])
    stroke(draw, [(15, 3), (17.5, 5.5), (17.5, 18.5), (15, 21)])


def draw_square(draw):
    rrect(draw, (4, 4, 20, 20), 2.5)


def draw_styles(draw):
    rrect(draw, (3.5, 4, 16.5, 9.5), 2)
    stroke(draw, [(16.5, 6.75), (19, 6.75), (19, 12), (14.5, 12)])
    rrect(draw, (9, 12, 14.5, 18), 1.5)


def draw_page_setup(draw):
    page_outline(draw)
    dashed(draw, (8, 5), (16, 5))
    dashed(draw, (16, 5), (16, 19))
    dashed(draw, (16, 19), (8, 19))
    dashed(draw, (8, 19), (8, 5))


def draw_flag_multi(draw):
    stroke(draw, [(5, 3), (5, 21)])
    stroke(draw, [(5, 4), (17, 4), (14, 7.5), (17, 11), (5, 11)])
    stroke(draw, [(5, 12.5), (17, 12.5), (14, 16), (17, 19.5), (5, 19.5)])


def draw_red_line_top(draw):
    stroke(draw, [(3, 16), (21, 16)])
    stroke(draw, [(12, 14), (12, 7)])
    stroke(draw, [(9.5, 9.5), (12, 7), (14.5, 9.5)])


def draw_red_line_bottom(draw):
    stroke(draw, [(3, 8), (21, 8)])
    stroke(draw, [(12, 10), (12, 17)])
    stroke(draw, [(9.5, 14.5), (12, 17), (14.5, 14.5)])


ICONS = {
    "font-hei": draw_font_hei,
    "font-kai": draw_font_kai,
    "font-fang": draw_font_fang,
    "page-number-center": draw_page_number_center,
    "page-number-right": draw_page_number_right,
    "page-number-outside": draw_page_number_outside,
    "file-pdf": draw_file_pdf,
    "file-plus": draw_file_plus,
    "header-minus": draw_header_minus,
    "footer-minus": draw_footer_minus,
    "table-minus": draw_table_minus,
    "space-cn": draw_space_cn,
    "brackets-six": draw_brackets_six,
    "square": draw_square,
    "styles": draw_styles,
    "page-setup": draw_page_setup,
    "flag-multi": draw_flag_multi,
    "red-line-top": draw_red_line_top,
    "red-line-bottom": draw_red_line_bottom,
}


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for name, painter in ICONS.items():
        canvas = new_canvas()
        painter(ImageDraw.Draw(canvas))
        icon = canvas.resize((SIZE, SIZE), Image.Resampling.LANCZOS)
        icon.save(OUT / (name + ".png"), optimize=True)
        print("生成", name + ".png")


if __name__ == "__main__":
    main()
