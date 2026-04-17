#!/usr/bin/env python3
"""
通用PPT生成器
用法: python ppt_gen.py input.yaml output.pptx

支持的幻灯片类型（在YAML中用 type 字段指定）：
  cover        — 封面（大标题 + 副标题 + 日期）
  bullets      — 标题 + 要点列表
  data_cards   — 标题 + 数据卡片（展示数字/指标）
  two_column   — 两栏对比
  table        — 表格
  timeline     — 时间线/阶段
  grid         — 网格卡片（2x2，适合四要素）
  quote        — 引言/金句高亮
  comparison   — 行式对比（适合多对象横向比较）
  closing      — 结语/致谢页
"""

import sys
import yaml
import argparse
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# ─── 主题色方案 ───────────────────────────────────────────────
THEMES = {
    "blue": {
        "primary":   RGBColor(0x1a, 0x52, 0x76),
        "secondary": RGBColor(0x2e, 0x86, 0xc1),
        "accent":    RGBColor(0x1e, 0x84, 0x49),
        "danger":    RGBColor(0xC0, 0x39, 0x2B),
        "purple":    RGBColor(0x5B, 0x2C, 0x6F),
    },
    "dark": {
        "primary":   RGBColor(0x1c, 0x1c, 0x2e),
        "secondary": RGBColor(0x2e, 0x86, 0xc1),
        "accent":    RGBColor(0x27, 0xae, 0x60),
        "danger":    RGBColor(0xe7, 0x4c, 0x3c),
        "purple":    RGBColor(0x8e, 0x44, 0xad),
    },
    "green": {
        "primary":   RGBColor(0x0e, 0x6b, 0x3b),
        "secondary": RGBColor(0x1e, 0x84, 0x49),
        "accent":    RGBColor(0x2e, 0x86, 0xc1),
        "danger":    RGBColor(0xC0, 0x39, 0x2B),
        "purple":    RGBColor(0x5B, 0x2C, 0x6F),
    },
    "red": {
        "primary":   RGBColor(0x7b, 0x24, 0x1c),
        "secondary": RGBColor(0xC0, 0x39, 0x2B),
        "accent":    RGBColor(0x2e, 0x86, 0xc1),
        "danger":    RGBColor(0x5B, 0x2C, 0x6F),
        "purple":    RGBColor(0x1e, 0x84, 0x49),
    },
}

# 颜色名称映射（YAML中用字符串指定颜色）
COLOR_ALIASES = {
    "primary":   0,
    "secondary": 1,
    "accent":    2,
    "danger":    3,
    "purple":    4,
    "blue":   RGBColor(0x1a, 0x52, 0x76),
    "green":  RGBColor(0x1e, 0x84, 0x49),
    "red":    RGBColor(0xC0, 0x39, 0x2B),
    "purple_c": RGBColor(0x5B, 0x2C, 0x6F),
    "teal":   RGBColor(0x0e, 0x7c, 0x7b),
    "orange": RGBColor(0xd3, 0x54, 0x00),
}

WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
DARK_GRAY = RGBColor(0x2c, 0x3e, 0x50)
LIGHT_BG  = RGBColor(0xF8, 0xF9, 0xFA)
MID_GRAY  = RGBColor(0x95, 0xA5, 0xA6)


# ─── 辅助函数 ─────────────────────────────────────────────────

def resolve_color(name, theme):
    """将颜色名解析为 RGBColor"""
    if isinstance(name, RGBColor):
        return name
    if name is None:
        return theme["primary"]
    mapping = {
        "primary": theme["primary"],
        "secondary": theme["secondary"],
        "accent": theme["accent"],
        "danger": theme["danger"],
        "purple": theme["purple"],
        "blue":   RGBColor(0x1a, 0x52, 0x76),
        "green":  RGBColor(0x1e, 0x84, 0x49),
        "red":    RGBColor(0xC0, 0x39, 0x2B),
        "teal":   RGBColor(0x0e, 0x7c, 0x7b),
        "orange": RGBColor(0xd3, 0x54, 0x00),
        "gray":   MID_GRAY,
        "white":  WHITE,
        "dark":   DARK_GRAY,
    }
    return mapping.get(str(name).lower(), theme["primary"])


def add_bg(slide, color=WHITE):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, left, top, width, height, text,
             size=18, bold=False, color=DARK_GRAY,
             align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.text = str(text)
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.alignment = align
    p.font.name = "Microsoft YaHei"
    return tb


def add_multiline(slide, left, top, width, height, lines,
                  size=16, color=DARK_GRAY, line_spacing=8):
    """将列表渲染为多行文本框（支持空行）"""
    tb = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = str(line) if line else ""
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.name = "Microsoft YaHei"
        p.space_after = Pt(line_spacing)
    return tb


def draw_header(slide, theme, accent_color=None):
    """绘制顶部细线"""
    c = accent_color or theme["primary"]
    add_rect(slide, 0, 0, 13.333, 0.07, c)


def draw_slide_title(slide, theme, title, color=None):
    """绘制幻灯片标题"""
    c = color or theme["primary"]
    draw_header(slide, theme, c)
    add_text(slide, 0.8, 0.35, 11.7, 0.65, title, 32, True, c)


# ─── 幻灯片类型渲染函数 ───────────────────────────────────────

def render_cover(slide, data, theme):
    """封面"""
    bg = resolve_color(data.get("bg_color", "primary"), theme)
    add_bg(slide, bg)

    title = data.get("title", "标题")
    subtitle = data.get("subtitle", "")
    date = data.get("date", "")
    tag = data.get("tag", "")

    add_text(slide, 1, 2.0, 11.333, 1.4, title,
             46, True, WHITE, PP_ALIGN.CENTER)

    if subtitle:
        add_text(slide, 1, 3.5, 11.333, 0.8, subtitle,
                 22, False, RGBColor(0xAE, 0xBF, 0xCE), PP_ALIGN.CENTER)

    # 分隔线
    add_rect(slide, 5.0, 4.5, 3.333, 0.025,
             RGBColor(0x85, 0x99, 0xA6))

    info_parts = [x for x in [tag, date] if x]
    if info_parts:
        add_text(slide, 1, 4.7, 11.333, 0.5, "  |  ".join(info_parts),
                 15, False, RGBColor(0x85, 0x99, 0xA6), PP_ALIGN.CENTER)


def render_bullets(slide, data, theme):
    """标题 + 要点列表"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    items = data.get("items", [])
    # 自动计算字号（条目越多字越小）
    size = max(13, 20 - max(0, len(items) - 4))

    # 转换 **粗体** 语法（简化：去掉星号标记，整行加粗）
    processed = []
    for item in items:
        if item:
            processed.append(("▪ " + str(item)) if not str(item).startswith(("▪", "—", "•", " ", "\t")) else str(item))
        else:
            processed.append("")

    add_multiline(slide, 1.0, 1.4, 11.0, 5.8, processed, size, DARK_GRAY, 6)

    # 可选：底部强调文字
    if data.get("highlight"):
        add_text(slide, 1.0, 6.5, 11.0, 0.7,
                 data["highlight"], 18, True, color, PP_ALIGN.CENTER)


def render_data_cards(slide, data, theme):
    """数据卡片（展示3-4个大数字）"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    cards = data.get("cards", [])
    n = len(cards)
    if n == 0:
        return

    card_w = min(3.8, 11.5 / n)
    gap = (13.333 - card_w * n) / (n + 1)

    for i, card in enumerate(cards):
        x = gap + i * (card_w + gap)
        c = resolve_color(card.get("color"), theme)
        r, g, b = c[0], c[1], c[2]
        bg_c = RGBColor(
            min(255, r + 210),
            min(255, g + 210),
            min(255, b + 210)
        )
        add_rect(slide, x, 1.4, card_w, 3.8, bg_c)
        add_rect(slide, x, 1.4, card_w, 0.07, c)

        number = str(card.get("number", ""))
        num_size = 38 if len(number) <= 6 else 28
        add_text(slide, x, 1.7, card_w, 1.2,
                 number, num_size, True, c, PP_ALIGN.CENTER)

        label = str(card.get("label", ""))
        add_text(slide, x, 3.1, card_w, 1.2,
                 label, 14, False, DARK_GRAY, PP_ALIGN.CENTER)

        if card.get("sub"):
            add_text(slide, x, 4.3, card_w, 0.7,
                     str(card["sub"]), 12, False, MID_GRAY, PP_ALIGN.CENTER)

    if data.get("note"):
        add_text(slide, 1.0, 5.8, 11.0, 0.7,
                 data["note"], 15, False, MID_GRAY, PP_ALIGN.CENTER)


def render_two_column(slide, data, theme):
    """两栏对比"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    left  = data.get("left",  {})
    right = data.get("right", {})
    col_w = 5.6

    for col_data, x in [(left, 0.5), (right, 7.1)]:
        c = resolve_color(col_data.get("color"), theme)
        # 列标题背景
        add_rect(slide, x, 1.35, col_w, 0.6, c)
        add_text(slide, x, 1.35, col_w, 0.6,
                 col_data.get("title", ""), 18, True, WHITE, PP_ALIGN.CENTER)
        # 内容
        items = col_data.get("items", [])
        size = max(13, 19 - max(0, len(items) - 4))
        lines = [("▪ " + str(it)) if it else "" for it in items]
        add_rect(slide, x, 1.95, col_w, 5.2, LIGHT_BG)
        add_multiline(slide, x + 0.2, 2.1, col_w - 0.3, 4.8, lines, size, DARK_GRAY, 8)

    # 中间 vs 分隔
    if data.get("vs", True):
        add_text(slide, 5.9, 3.5, 1.5, 0.8, "VS",
                 24, True, MID_GRAY, PP_ALIGN.CENTER)


def render_table(slide, data, theme):
    """表格"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    headers = data.get("headers", [])
    rows    = data.get("rows", [])
    if not headers:
        return

    n_cols = len(headers)
    col_w  = 11.5 / n_cols
    row_h  = min(0.7, 5.5 / max(len(rows) + 1, 1))
    start_y = 1.35
    start_x = 0.9

    # 表头
    for j, h in enumerate(headers):
        add_rect(slide, start_x + j * col_w, start_y, col_w, row_h, color)
        add_text(slide, start_x + j * col_w + 0.05, start_y,
                 col_w - 0.1, row_h, str(h), 15, True, WHITE, PP_ALIGN.LEFT)

    # 数据行
    for i, row in enumerate(rows):
        y = start_y + (i + 1) * row_h
        bg = LIGHT_BG if i % 2 == 0 else WHITE
        add_rect(slide, start_x, y, 11.5, row_h, bg)
        for j, cell in enumerate(row):
            add_text(slide, start_x + j * col_w + 0.05, y,
                     col_w - 0.1, row_h, str(cell), 14, False, DARK_GRAY)


def render_timeline(slide, data, theme):
    """时间线/阶段"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    stages = data.get("stages", [])
    n = len(stages)
    if n == 0:
        return

    # 水平时间线（≤5个）vs 垂直列表（>5个）
    if n <= 5:
        stage_w = min(2.4, 12.0 / n)
        gap = (13.333 - stage_w * n) / (n + 1)
        # 水平连线
        line_y = 3.5
        add_rect(slide, gap, line_y + 0.35, 13.333 - 2 * gap, 0.04, MID_GRAY)

        for i, st in enumerate(stages):
            x = gap + i * (stage_w + gap)
            c = resolve_color(st.get("color"), theme)
            # 圆点（用小正方形代替）
            add_rect(slide, x + stage_w / 2 - 0.15, line_y + 0.2, 0.3, 0.3, c)
            # 标签
            add_text(slide, x, 1.4, stage_w, 0.6,
                     st.get("label", ""), 17, True, c, PP_ALIGN.CENTER)
            add_text(slide, x, 2.0, stage_w, 0.4,
                     st.get("period", ""), 13, False, MID_GRAY, PP_ALIGN.CENTER)
            add_text(slide, x, 4.0, stage_w, 2.8,
                     st.get("desc", ""), 12, False, DARK_GRAY, PP_ALIGN.CENTER)
    else:
        # 垂直列表
        row_h = min(0.85, 6.0 / n)
        for i, st in enumerate(stages):
            y = 1.4 + i * row_h
            c = resolve_color(st.get("color"), theme)
            add_rect(slide, 0.8, y, 0.12, row_h * 0.85, c)
            add_text(slide, 1.2, y, 3.0, row_h * 0.85,
                     st.get("label", ""), 16, True, c)
            add_text(slide, 4.5, y, 2.0, row_h * 0.85,
                     st.get("period", ""), 13, False, MID_GRAY)
            add_text(slide, 7.0, y, 5.8, row_h * 0.85,
                     st.get("desc", ""), 13, False, DARK_GRAY)


def render_grid(slide, data, theme):
    """2x2 网格卡片（四要素/四象限）"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    cards = data.get("cards", [])[:4]
    positions = [(0.4, 1.35), (6.9, 1.35), (0.4, 4.3), (6.9, 4.3)]
    card_w, card_h = 6.0, 2.7

    for i, (card, (x, y)) in enumerate(zip(cards, positions)):
        c = resolve_color(card.get("color"), theme)
        add_rect(slide, x, y, card_w, card_h, LIGHT_BG)
        add_rect(slide, x, y, 0.12, card_h, c)
        # 可选数字徽章
        if card.get("number"):
            add_text(slide, x + 0.3, y + 0.05, 1.2, 0.55,
                     str(card["number"]), 26, True, c)
            add_text(slide, x + 1.5, y + 0.1, 4.3, 0.5,
                     card.get("title", ""), 18, True, DARK_GRAY)
        else:
            add_text(slide, x + 0.3, y + 0.1, 5.5, 0.5,
                     card.get("title", ""), 18, True, c)

        desc = card.get("desc", "")
        add_text(slide, x + 0.3, y + 0.8, 5.5, 1.7,
                 str(desc), 14, False, DARK_GRAY)


def render_quote(slide, data, theme):
    """引言/金句高亮"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_header(slide, theme, color)

    quote = data.get("text", "")
    author = data.get("author", "")
    context = data.get("context", "")

    # 左侧大引号装饰
    r, g, b = color[0], color[1], color[2]
    add_text(slide, 0.5, 1.0, 1.0, 1.5, "\u201c",
             80, True, RGBColor(
                 min(255, r + 200),
                 min(255, g + 200),
                 min(255, b + 200)
             ))

    # 引文本体
    q_size = max(18, 32 - max(0, len(quote) - 60) // 5)
    add_text(slide, 1.2, 1.5, 11.0, 3.5, quote,
             q_size, True, DARK_GRAY, PP_ALIGN.LEFT)

    # 分隔线
    add_rect(slide, 1.2, 5.2, 2.0, 0.04, color)

    if author:
        add_text(slide, 1.2, 5.5, 6.0, 0.5, author,
                 16, True, color)
    if context:
        add_text(slide, 1.2, 6.1, 11.0, 0.5, context,
                 14, False, MID_GRAY)


def render_comparison(slide, data, theme):
    """行式对比（多对象横向比较）"""
    add_bg(slide, WHITE)
    color = resolve_color(data.get("color"), theme)
    draw_slide_title(slide, theme, data.get("title", ""), color)

    rows_data = data.get("rows", [])
    n = len(rows_data)
    if n == 0:
        return

    row_h = min(0.95, 5.8 / n)
    for i, row in enumerate(rows_data):
        y = 1.4 + i * row_h
        c = resolve_color(row.get("color"), theme)
        bg = LIGHT_BG if i % 2 == 0 else WHITE
        add_rect(slide, 0.8, y, 11.5, row_h * 0.88, bg)
        # 左侧色条
        add_rect(slide, 0.8, y, 0.1, row_h * 0.88, c)
        # 标签
        add_text(slide, 1.1, y + 0.08, 2.8, row_h * 0.7,
                 row.get("label", ""), 17, True, c)
        # 差异描述
        add_text(slide, 4.2, y + 0.08, 5.5, row_h * 0.7,
                 row.get("diff", ""), 14, False, DARK_GRAY)
        # 标签徽章
        if row.get("tag"):
            add_text(slide, 10.2, y + 0.12, 2.0, row_h * 0.65,
                     row["tag"], 12, False, MID_GRAY, PP_ALIGN.RIGHT)


def render_closing(slide, data, theme):
    """结语页"""
    bg = resolve_color(data.get("bg_color", "primary"), theme)
    add_bg(slide, bg)

    title = data.get("title", "")
    subtitle = data.get("subtitle", "")
    lines = data.get("lines", [])

    add_text(slide, 1, 2.2, 11.333, 1.2, title,
             40, True, WHITE, PP_ALIGN.CENTER)

    if subtitle:
        add_text(slide, 1, 3.5, 11.333, 0.7, subtitle,
                 20, False, RGBColor(0xAE, 0xBF, 0xCE), PP_ALIGN.CENTER)

    add_rect(slide, 5.0, 4.4, 3.333, 0.03, RGBColor(0x85, 0x99, 0xA6))

    for i, line in enumerate(lines):
        add_text(slide, 1, 4.7 + i * 0.55, 11.333, 0.5,
                 str(line), 16, False, RGBColor(0xAE, 0xBF, 0xCE), PP_ALIGN.CENTER)


# ─── 渲染分发器 ──────────────────────────────────────────────

RENDERERS = {
    "cover":      render_cover,
    "bullets":    render_bullets,
    "data_cards": render_data_cards,
    "two_column": render_two_column,
    "table":      render_table,
    "timeline":   render_timeline,
    "grid":       render_grid,
    "quote":      render_quote,
    "comparison": render_comparison,
    "closing":    render_closing,
}


# ─── 主函数 ──────────────────────────────────────────────────

def build_ppt(yaml_path: str, output_path: str):
    with open(yaml_path, "r", encoding="utf-8") as f:
        config = yaml.safe_load(f)

    meta   = config.get("meta", {})
    slides = config.get("slides", [])

    theme_name = meta.get("theme", "blue")
    theme = THEMES.get(theme_name, THEMES["blue"])

    prs = Presentation()
    prs.slide_width  = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]

    for i, slide_data in enumerate(slides):
        slide_type = slide_data.get("type", "bullets")
        renderer = RENDERERS.get(slide_type)
        if renderer is None:
            print(f"[警告] 第 {i+1} 张：未知类型 '{slide_type}'，已跳过")
            continue
        slide = prs.slides.add_slide(blank_layout)
        renderer(slide, slide_data, theme)
        print(f"  [{i+1}/{len(slides)}] {slide_type}: {slide_data.get('title', '')[:40]}")

    prs.save(output_path)
    print(f"\n✓ 已生成：{output_path}（共 {len(prs.slides)} 张幻灯片）")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="通用PPT生成器")
    parser.add_argument("input",  help="YAML配置文件路径")
    parser.add_argument("output", help="输出PPTX路径")
    args = parser.parse_args()
    build_ppt(args.input, args.output)
