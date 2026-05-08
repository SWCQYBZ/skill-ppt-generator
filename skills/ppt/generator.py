"""PPT 生成核心逻辑：Qwen 文案 → 关键词提取 → 豆包配图 → 图表渲染 → .pptx"""

import os
import re
import io
import sys
import time
from concurrent.futures import ThreadPoolExecutor

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

from utils.qwen_client import chat
from utils.image_client import generate_image
from config.settings import settings
from .styles import (
    SLIDE_WIDTH, SLIDE_HEIGHT,
    MARGIN_LEFT, CONTENT_WIDTH,
    COLOR_BG_DARK, COLOR_BG_LIGHT, COLOR_ACCENT,
    COLOR_TITLE, COLOR_SUBTITLE, COLOR_BODY, COLOR_SLIDE_TITLE,
    CHART_COLORS, TABLE_HEADER_BG, TABLE_HEADER_TEXT, TABLE_BORDER,
    FONT, SIZE_COVER_TITLE, SIZE_COVER_SUBTITLE,
    SIZE_SLIDE_TITLE, SIZE_BODY, SIZE_SMALL,
)
from .style_lookup import match_style, parse_color_ref, parse_layout, parse_elements

SYSTEM_PROMPT = """你是一个 PPT 文案专家。根据主题生成 PPT 文案，严格遵循以下格式。

格式示例：
## 2026年人工智能发展趋势
全球AI产业全景与未来展望

## 市场规模与增长
- 全球 AI 芯片市场 2025 年预计突破 1100 亿美元，同比增长 35%
- 中国市场需求旺盛，国产替代进程加速推进，2025 年国产芯片份额达 25%
| 年份 | 全球市场(亿美元) | 增速 |
| 2020 | 280 | 20% |

## 技术趋势
- 大语言模型参数规模持续突破，千亿参数已成行业标配
- 多模态能力从文本扩展至图像、视频、音频，应用场景显著拓宽
- 低代码 AI 开发平台兴起，开发者数量预计增长 300%

规则：
- 第一行 ## 标题 是 PPT 总标题，第二行是副标题
- 往后每页用 ## 标题 开头，下面用 - 列出 6~8 条要点，每条必须包含具体数据或案例
- 总共 10~14 页（含封面），文字内容充实丰富，确保 PPT 页面不空旷
- 直接输出 Markdown，不要 ``` 包裹

表格使用原则：
- 只有涉及**具体数据**（市场规模、财务数据、性能对比等）时，才在要点后追加 pipe table 附上数据
- 纯概念介绍、趋势分析页不要表格
- 带表格的页面不超过 40%
- 每个 ## 就是一页幻灯片"""


# ── 关键词提取 ──────────────────────────────────────────

def extract_keywords(topic: str) -> list[str]:
    """从主题中提取关键词，用于增强图片和文案的针对性"""
    parts = re.split(r'[，,、/\\\s]+', topic)
    keywords = [p.strip() for p in parts if len(p.strip()) >= 2]
    return keywords if keywords else [topic]


# ── Markdown 解析 ───────────────────────────────────────

def _parse_pipe_table(lines: list[str]) -> dict:
    """将连续的 pipe table 行解析为 {headers, rows}"""
    headers = []
    rows = []
    for line in lines:
        line = line.strip()
        # 跳过分隔行 |---|---|---|
        if re.match(r'^\|[\s\-:]+\|$', line):
            continue
        cells = [c.strip() for c in line.split("|")[1:-1]]
        if not headers:
            headers = cells
        else:
            if cells:
                rows.append(cells)
    return {"headers": headers, "rows": rows}


def _is_chart_data(table_data: dict) -> bool:
    """判断表格数据是否适合渲染为柱状图（50%+ 数值列 → 图表）"""
    headers = table_data["headers"]
    rows = table_data["rows"]
    if len(headers) < 2 or not rows:
        return False
    numeric = 0
    total = 0
    for row in rows:
        for j in range(1, len(headers)):
            v = re.sub(r'[$,%]', '', row[j]).strip().replace(",", "")
            if re.match(r'^[\d.]+', v):
                numeric += 1
            total += 1
    return total > 0 and numeric / total > 0.5


def parse_markdown(raw: str) -> dict:
    """将 Qwen 返回的 Markdown 解析为幻灯片数据结构，含表格支持"""
    lines = raw.strip().split("\n")

    title = ""
    subtitle = ""
    slides = []
    current = None
    # 表格收集
    table_lines = []
    in_table = False

    for line in lines:
        stripped = line.strip()

        # Pipe table 行
        if stripped.startswith("|") and stripped.endswith("|"):
            table_lines.append(line)
            in_table = True
            continue
        else:
            # 表格结束 → 存入当前 slide
            if in_table and table_lines:
                if current is not None:
                    td = _parse_pipe_table(table_lines)
                    if td["headers"]:
                        current.setdefault("tables", []).append(td)
                table_lines = []
                in_table = False

        # ## 标题
        if stripped.startswith("## "):
            if current is not None:
                slides.append(current)
            text = stripped[3:].strip()
            if not title:
                title = text
                current = None
            else:
                current = {"title": text, "points": [], "tables": []}

        # - 要点
        elif stripped.startswith("- ") and current is not None:
            point = stripped[2:].strip()
            if point:
                current["points"].append(point)

        # 纯文字行 → 封面副标题
        elif stripped and not stripped.startswith("#") and not stripped.startswith("-"):
            if title and not subtitle and not slides:
                subtitle = stripped

    # 收尾表格
    if in_table and table_lines and current is not None:
        td = _parse_pipe_table(table_lines)
        if td["headers"]:
            current.setdefault("tables", []).append(td)

    if current is not None:
        slides.append(current)

    return {"title": title, "subtitle": subtitle, "slides": slides}


# ── PPT 渲染辅助函数 ────────────────────────────────────

def _set_bg(slide, color: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_text(slide, left, top, width, height, text,
              font_size=SIZE_BODY, bold=False, color=COLOR_BODY,
              alignment=PP_ALIGN.LEFT):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = FONT
    p.font.size = font_size
    p.font.bold = bold
    p.font.color.rgb = color
    p.alignment = alignment
    return tf


def _add_bullets(slide, left, top, width, height, points):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    for i, point in enumerate(points):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"  {point}"
        p.font.name = FONT
        p.font.size = Pt(20)
        p.font.color.rgb = COLOR_BODY
        p.space_after = Pt(12)


def _add_accent_line(slide, left, top, width, color=None):
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, Pt(4))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color or COLOR_ACCENT
    shape.line.fill.background()


def _add_image_shape(slide, image_bytes: bytes, left, top, width, height):
    stream = io.BytesIO(image_bytes)
    return slide.shapes.add_picture(stream, left, top, width, height)


def _set_cell_font(cell, text, font_size=SIZE_SMALL, bold=False,
                   color=COLOR_BODY, alignment=PP_ALIGN.CENTER):
    cell.text = text
    for p in cell.text_frame.paragraphs:
        p.font.name = FONT
        p.font.size = font_size
        p.font.bold = bold
        p.font.color.rgb = color
        p.alignment = alignment


# ── 花边装饰 ──────────────────────────────────────────────

def _apply_decorations(slide, style: dict | None, slide_type: str = "content",
                       slide_index: int = 0):
    """根据排版风格在幻灯片上应用花边装饰，每页略有变化"""
    if not style:
        return
    pos_list = parse_layout(style.get("位置布局", ""))
    primary, secondary = parse_color_ref(style.get("颜色参考", ""))

    # 封面有背景图时不叠加装饰
    if slide_type == "cover" and any(
        s for s in slide.shapes if hasattr(s, "image")
    ):
        return

    variant = slide_index % 3

    # ── 底部厚色带 (参考花边图片: 厚实底部色条) ──
    band_h = Inches(0.45)
    band_top = SLIDE_HEIGHT - band_h
    _deco_rect(slide, 0, band_top, SLIDE_WIDTH, band_h, primary)
    # 色带上方细辅线
    _deco_rect(slide, 0, band_top - Pt(1.5), SLIDE_WIDTH, Pt(1.5), secondary)

    # ── 色带内小装饰 (3 种变体) ──
    from pptx.enum.shapes import MSO_SHAPE
    d = Inches(0.22)
    dot_y = band_top + (band_h - d) / 2
    if variant == 0:
        _deco_shape(slide, MSO_SHAPE.OVAL, Inches(0.5), dot_y, d, d, secondary)
        _deco_shape(slide, MSO_SHAPE.RECTANGLE,
                    SLIDE_WIDTH - Inches(0.72), dot_y, d, d, secondary)
    elif variant == 1:
        _deco_shape(slide, MSO_SHAPE.OVAL, Inches(0.5), dot_y, d, d, secondary)
        _deco_shape(slide, MSO_SHAPE.OVAL,
                    SLIDE_WIDTH - Inches(0.72), dot_y, d, d, secondary)
    else:
        _deco_rect(slide, Inches(0.5), dot_y + Pt(2), Pt(3), d - Pt(4), secondary)
        _deco_shape(slide, MSO_SHAPE.RECTANGLE,
                    SLIDE_WIDTH - Inches(0.72), dot_y, d, d, secondary)

    # ── 顶部细线 ──
    if "页眉" in pos_list or slide_type == "cover":
        _deco_rect(slide, Inches(0.6), Inches(0.15), Inches(12.1), Pt(1.5), primary)

    # ── 四角小装饰 ──
    corners = [p for p in pos_list if "角" in p]
    if corners:
        # 解析具体角落位置
        corner_targets = []
        for c in corners:
            if c == "四角":
                corner_targets.extend(["左上角", "右上角", "左下角", "右下角"])
            elif c == "角落":
                # 默认: 对角装饰（随 variant 切换）
                if variant % 2 == 0:
                    corner_targets.extend(["左上角", "右下角"])
                else:
                    corner_targets.extend(["右上角", "左下角"])
            elif c in ("左上角", "右上角", "左下角", "右下角"):
                corner_targets.append(c)
        if corner_targets:
            _deco_corners(slide, secondary, corner_targets, variant)


def _deco_rect(slide, left, top, width, height, color):
    """添加纯色矩形"""
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def _deco_shape(slide, shape_type, left, top, width, height, color):
    """添加自定义形状"""
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def _deco_corners(slide, color, corners: list[str], variant: int):
    """角落装饰 — 小圆点或小方块"""
    from pptx.enum.shapes import MSO_SHAPE
    size = Inches(0.14)
    margin = Inches(0.35)
    all_positions = {
        "左上角": (margin, margin),
        "右上角": (SLIDE_WIDTH - margin - size, margin),
        "左下角": (margin, SLIDE_HEIGHT - Inches(0.6)),
        "右下角": (SLIDE_WIDTH - margin - size, SLIDE_HEIGHT - Inches(0.6)),
    }
    for i, c in enumerate(corners):
        if c not in all_positions:
            continue
        x, y = all_positions[c]
        st = MSO_SHAPE.OVAL if (variant + i) % 2 == 0 else MSO_SHAPE.RECTANGLE
        shape = slide.shapes.add_shape(st, x, y, size, size)
        shape.fill.solid()
        shape.fill.fore_color.rgb = color
        shape.line.fill.background()


# ── 封面 ────────────────────────────────────────────────

def _build_cover(slide, ppt_data: dict, cover_image: bytes | None = None,
                 style: dict | None = None):
    """封面页"""
    primary, accent_color = parse_color_ref(style.get("颜色参考", "")) if style else (None, None)
    ac = accent_color or COLOR_ACCENT
    pc = primary or COLOR_ACCENT
    from datetime import date

    if cover_image:
        _add_image_shape(slide, cover_image, 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT)
        from pptx.enum.shapes import MSO_SHAPE
        overlay = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT)
        overlay.fill.solid()
        overlay.fill.fore_color.rgb = RGBColor(0x00, 0x00, 0x00)
        from pptx.oxml.ns import qn
        spPr = overlay._element.find(qn('p:spPr'))
        if spPr is not None:
            sf = spPr.find(qn('a:solidFill'))
            if sf is not None:
                sc = sf.find(qn('a:srgbClr'))
                if sc is not None:
                    sc.append(sc.makeelement(qn('a:alpha'), {'val': '45000'}))
        overlay.line.fill.background()

        # 底部装饰条 + 日期
        _deco_rect(slide, 0, SLIDE_HEIGHT - Inches(0.5), SLIDE_WIDTH, Inches(0.5), ac)
        _deco_rect(slide, 0, SLIDE_HEIGHT - Inches(0.52), SLIDE_WIDTH, Pt(2), pc)
        _add_text(slide, MARGIN_LEFT, SLIDE_HEIGHT - Inches(0.42), Inches(5), Inches(0.35),
                  f"{date.today().strftime('%Y年%m月')}", font_size=Pt(14),
                  color=RGBColor(0xFF, 0xFF, 0xFF))

        # 主标题区
        _add_accent_line(slide, MARGIN_LEFT, Inches(2.8), Inches(1.5), color=ac)
        _add_text(slide, MARGIN_LEFT, Inches(3.0), CONTENT_WIDTH, Inches(1.2),
                  ppt_data["title"], font_size=SIZE_COVER_TITLE,
                  bold=True, color=COLOR_TITLE)
        if ppt_data.get("subtitle"):
            _add_text(slide, MARGIN_LEFT, Inches(4.2), CONTENT_WIDTH, Inches(0.8),
                      ppt_data["subtitle"], font_size=SIZE_COVER_SUBTITLE,
                      color=COLOR_SUBTITLE)
    else:
        _set_bg(slide, COLOR_BG_DARK)
        # 底部装饰
        _deco_rect(slide, 0, SLIDE_HEIGHT - Inches(0.5), SLIDE_WIDTH, Inches(0.5), ac)
        _deco_rect(slide, 0, SLIDE_HEIGHT - Inches(0.52), SLIDE_WIDTH, Pt(2), pc)
        _add_text(slide, MARGIN_LEFT, SLIDE_HEIGHT - Inches(0.42), Inches(5), Inches(0.35),
                  f"{date.today().strftime('%Y年%m月')}", font_size=Pt(14),
                  color=RGBColor(0xCC, 0xD5, 0xE0))

        _add_accent_line(slide, MARGIN_LEFT, Inches(2.8), Inches(1.5), color=ac)
        _add_text(slide, MARGIN_LEFT, Inches(3.0), CONTENT_WIDTH, Inches(1.2),
                  ppt_data["title"], font_size=SIZE_COVER_TITLE,
                  bold=True, color=COLOR_TITLE)
        if ppt_data.get("subtitle"):
            _add_text(slide, MARGIN_LEFT, Inches(4.2), CONTENT_WIDTH, Inches(0.8),
                      ppt_data["subtitle"], font_size=SIZE_COVER_SUBTITLE,
                      color=COLOR_SUBTITLE)


# ── 结尾页 ────────────────────────────────────────────────

def _build_closing(slide, style: dict | None = None):
    """结尾感谢页"""
    primary, _ = parse_color_ref(style.get("颜色参考", "")) if style else (None, None)
    pc = primary or COLOR_ACCENT

    _set_bg(slide, COLOR_BG_LIGHT)
    _deco_rect(slide, 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT, COLOR_BG_LIGHT)

    # 居中大号强调线
    _add_accent_line(slide, Inches(5.5), Inches(3.0), Inches(2.3), color=pc)
    # 感谢文字
    _add_text(slide, 0, Inches(3.2), SLIDE_WIDTH, Inches(1.0),
              "感谢聆听", font_size=Pt(40), bold=True,
              color=COLOR_SLIDE_TITLE, alignment=PP_ALIGN.CENTER)
    _add_text(slide, 0, Inches(4.2), SLIDE_WIDTH, Inches(0.6),
              "Thank You", font_size=Pt(20),
              color=COLOR_BODY, alignment=PP_ALIGN.CENTER)

    # 底部装饰（与正文风格统一）
    band_h = Inches(0.45)
    _deco_rect(slide, 0, SLIDE_HEIGHT - band_h, SLIDE_WIDTH, band_h, pc)
    _deco_rect(slide, 0, SLIDE_HEIGHT - band_h, SLIDE_WIDTH, Pt(1.5), pc)


# ── 柱状图 ──────────────────────────────────────────────

def _build_chart(slide, table_data: dict, left, top, width, height):
    """将表格数据渲染为簇状柱状图"""
    from pptx.chart.data import CategoryChartData

    headers = table_data["headers"]
    rows = table_data["rows"]
    if len(headers) < 2 or not rows:
        return

    chart_data = CategoryChartData()
    chart_data.categories = [r[0] for r in rows]

    for i in range(1, len(headers)):
        values = []
        for r in rows:
            v = re.sub(r'[$,%]', '', r[i]).strip().replace(",", "")
            m = re.match(r'^[\d.]+', v)
            values.append(float(m.group()) if m else 0)
        chart_data.add_series(headers[i], values)

    chart_frame = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        left, top, width, height,
        chart_data,
    )
    chart = chart_frame.chart
    chart.has_legend = len(headers) > 2

    # 配色
    colors = CHART_COLORS
    for idx, series in enumerate(chart.series):
        if idx < len(colors):
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = colors[idx]

    return chart


# ── 表格 ────────────────────────────────────────────────

def _build_table(slide, table_data: dict, left, top, width, height):
    """将表格数据渲染为 PowerPoint 原生表格"""
    headers = table_data["headers"]
    rows = table_data["rows"]
    n_rows = len(rows) + 1
    n_cols = len(headers)

    tbl_shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    tbl = tbl_shape.table

    # 表头
    for j, h in enumerate(headers):
        _set_cell_font(tbl.cell(0, j), h, bold=True,
                       color=TABLE_HEADER_TEXT, alignment=PP_ALIGN.CENTER)
        tbl.cell(0, j).fill.solid()
        tbl.cell(0, j).fill.fore_color.rgb = TABLE_HEADER_BG

    # 数据行
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            _set_cell_font(tbl.cell(i + 1, j), val, alignment=PP_ALIGN.CENTER)
            tbl.cell(i + 1, j).fill.solid()
            tbl.cell(i + 1, j).fill.fore_color.rgb = COLOR_BG_LIGHT

    return tbl


# ── 内容页 ──────────────────────────────────────────────

def _build_content_slide(slide, slide_data: dict,
                         slide_image: bytes | None = None,
                         style: dict | None = None,
                         slide_index: int = 0):
    """内容页：有图表/表格时优先展示数据，否则展示配图"""
    _set_bg(slide, COLOR_BG_LIGHT)
    has_tables = bool(slide_data.get("tables"))
    _, accent_color = parse_color_ref(style.get("颜色参考", "")) if style else (None, None)
    ac = accent_color or COLOR_ACCENT

    # ── 标题 ──
    _add_text(slide, MARGIN_LEFT, Inches(0.4), CONTENT_WIDTH, Inches(0.7),
              slide_data["title"], font_size=SIZE_SLIDE_TITLE,
              bold=True, color=COLOR_SLIDE_TITLE)
    _add_accent_line(slide, MARGIN_LEFT, Inches(1.1), Inches(1.0), color=ac)

    # ── 有图表/表格的布局：文字上半 + 图表下半 ──
    if has_tables:
        # 文字区（上半部分）
        points = slide_data.get("points", [])
        if points:
            _add_bullets(slide, MARGIN_LEFT, Inches(1.4), CONTENT_WIDTH, Inches(2.0), points)

        # 图表/表格区（下半部分）
        chart_top = Inches(3.6)
        chart_w = CONTENT_WIDTH
        chart_h = Inches(4.0)

        td = slide_data["tables"][0]
        if _is_chart_data(td):
            _build_chart(slide, td, MARGIN_LEFT, chart_top, chart_w, chart_h)
        else:
            # 为表格计算合适的列宽
            n_cols = len(td["headers"])
            col_w = chart_w // n_cols if n_cols else chart_w
            _build_table(slide, td, MARGIN_LEFT, chart_top,
                         col_w * n_cols if n_cols else chart_w,
                         chart_h)

    # ── 无图表：文字 + 可选配图 ──
    else:
        if slide_image:
            img_w = Inches(5.0)
            img_h = Inches(5.0)
            img_left = SLIDE_WIDTH - img_w - Inches(0.5)
            img_top = Inches(1.5)
            _add_image_shape(slide, slide_image, img_left, img_top, img_w, img_h)
            text_w = SLIDE_WIDTH - img_left - Inches(0.3)
        else:
            text_w = CONTENT_WIDTH

        points = slide_data.get("points", [])
        if points:
            _add_bullets(slide, MARGIN_LEFT, Inches(1.5), text_w, Inches(5.5), points)

    _apply_decorations(slide, style, "content", slide_index)


# ── 图片提示词 ──────────────────────────────────────────

def _generate_cover_prompt(keywords: list[str], title: str) -> str:
    kw = "，".join(keywords[:3])
    return f"{kw}，{title}，全景宽幅摄影，大气专业"


def _generate_slide_prompt(keywords: list[str], slide_title: str) -> str:
    kw = "，".join(keywords[:3])
    return f"{kw}相关场景，{slide_title}，真实摄影，自然光线"


# ── PPT 生成器 ──────────────────────────────────────────

class PPTGenerator:
    """PPT 生成器（文案 + 配图 + 图表 + 文档解析 + 用户传图）"""

    def generate(self, topic: str = "", output_path: str | None = None,
                 from_file: str | None = None,
                 user_id: str | None = None,
                 user_images: list[str] | None = None) -> str:
        """生成 PPT

        Args:
            topic: PPT 主题（与 from_file 至少提供一个）
            output_path: 输出路径
            from_file: 文档路径（PDF/Excel/CSV/Docx）
            user_id: 用户 ID
            user_images: 用户上传图片路径列表
        """
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        _t0 = time.time()
        has_doc = bool(from_file)
        has_images = bool(user_images)

        # ── 0a. 文档解析 ──
        doc_context = ""
        doc_data = None
        doc_analysis = None
        if has_doc:
            print(f"[Doc] 正在解析文档: {from_file}")
            from skills.doc_parser import parse_document, analyze_document
            doc_data = parse_document(from_file)
            doc_analysis = analyze_document(doc_data)
            t = doc_analysis.get("suggested_topic", "")
            if t and not topic:
                topic = t
            if not topic:
                topic = doc_data["file_name"]
            doc_context = self._build_doc_context(doc_data, doc_analysis)
            print(f"[Doc] 文档解析完成: {doc_analysis.get('title', '')}")
            n_tables = len(doc_data.get("tables", []))
            if n_tables:
                print(f"[Doc] 发现 {n_tables} 个原始数据表格（已保留原文）")
        elif not topic:
            raise ValueError("需要指定主题 (topic) 或文档 (--from-file)")

        # ── 0b. 图片分析 ──
        image_analyses = None
        image_context = ""
        if has_images:
            from skills.vision_analyzer import analyze_images
            print(f"[Vision] 正在分析 {len(user_images)} 张用户图片（Qwen-VL）...")
            image_analyses = analyze_images(user_images, topic)
            n_ok = sum(1 for a in image_analyses if a.get("description"))
            print(f"[Vision] 图片分析完成: {n_ok}/{len(image_analyses)} 张成功")

        # ── 0c. 权重分析（仅当文档+图片同时存在）──
        primary_source = "document"
        if doc_data and image_analyses:
            doc_weight = self._compute_document_weight(doc_data, doc_analysis)
            img_weight = self._compute_image_weight(image_analyses)
            primary_source = self._determine_primary_source(doc_weight, img_weight)
            print(f"[Weight] 文档权重={doc_weight:.0f}, 图片权重={img_weight:.0f}, 主源={primary_source}")
            if image_analyses:
                image_context = self._build_image_context(image_analyses, primary_source)
        elif image_analyses:
            primary_source = "image"
            image_context = self._build_image_context(image_analyses, "image")
        elif doc_data:
            primary_source = "document"

        # 1. 关键词提取
        keywords = extract_keywords(topic)
        kw_str = "，".join(keywords)
        print(f"[KW] 提取关键词: {kw_str}")

        # 1.5 匹配花边排版风格
        style = match_style(topic, keywords)
        if style:
            print(f"[Style] 匹配风格: {style['行业/场景']} → {style['风格']} ({style['颜色参考']})")
        else:
            print("[Style] 未匹配到行业风格，使用默认排版")

        # 2. 构建 prompt（按权重优先级）
        print("[Qwen] 正在调用 Qwen 生成 PPT 文案...")
        user_msg_parts = [f"请为以下主题生成 PPT 文案：\n\n{topic}"]

        if primary_source == "document":
            user_msg_parts.append(f"\n\n=== 主要数据来源：文档 ===\n{doc_context}")
            if image_context:
                user_msg_parts.append(f"\n\n=== 辅助参考：图片分析 ===\n{image_context}")
        elif primary_source == "image":
            user_msg_parts.append(f"\n\n=== 主要数据来源：图片分析 ===\n{image_context}")
            if doc_context:
                user_msg_parts.append(f"\n\n=== 辅助参考：文档数据 ===\n{doc_context}")
        else:  # balanced
            if doc_context:
                user_msg_parts.append(f"\n\n=== 文档数据 ===\n{doc_context}")
            if image_context:
                user_msg_parts.append(f"\n\n=== 图片分析 ===\n{image_context}")

        user_msg = "\n".join(user_msg_parts)
        messages = [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_msg},
        ]

        # 封面配图与 Qwen 并行（只需 keywords + topic，不需等 Qwen 结果）
        cover_future = None
        if not user_images and settings.ark_available:
            print("  [Image] 预生成封面配图（与文案并行）...")
            from concurrent.futures import ThreadPoolExecutor as TPE
            pool = TPE(max_workers=1)
            cover_future = pool.submit(
                generate_image, _generate_cover_prompt(keywords, topic), "2560x1440"
            )

        raw = chat(messages, model="qwen-plus")
        ppt_data = parse_markdown(raw)
        ppt_data["keywords"] = keywords
        total = len(ppt_data["slides"]) + 1
        table_count = sum(len(s.get("tables", [])) for s in ppt_data["slides"])
        print(f"[OK] 文案生成完成，共 {total} 页（含 {table_count} 个数据表格） [{time.time()-_t0:.1f}s]")

        # 取回预生成封面（若已完成则立即返回）
        pre_generated_cover = None
        if cover_future:
            try:
                pre_generated_cover = cover_future.result()
            except Exception as e:
                print(f"  [Image] 封面预生成失败: {e}")

        # 3. 配图
        cover_image, slide_images = self._prepare_images(
            ppt_data, keywords, user_images, style, pre_generated_cover, image_analyses
        )
        _t_img = time.time()

        # 4. 构建 PPTX
        print(f"[Build] 正在生成 PPTX 文件... [{_t_img-_t0:.1f}s]")
        prs = Presentation()
        prs.slide_width = SLIDE_WIDTH
        prs.slide_height = SLIDE_HEIGHT
        blank = prs.slide_layouts[6]

        slide = prs.slides.add_slide(blank)
        _build_cover(slide, ppt_data, cover_image, style)

        for i, sd in enumerate(ppt_data["slides"]):
            slide = prs.slides.add_slide(blank)
            img = slide_images[i] if i < len(slide_images) else None
            _build_content_slide(slide, sd, img, style, slide_index=i)

        # 结尾页
        slide = prs.slides.add_slide(blank)
        _build_closing(slide, style)

        # 5. 保存
        os.makedirs(settings.PPT_OUTPUT_DIR, exist_ok=True)
        if output_path:
            filepath = output_path
        else:
            safe = re.sub(r'[\\/:*?"<>|]', "_", ppt_data["title"])
            filepath = os.path.join(settings.PPT_OUTPUT_DIR, f"{safe}.pptx")

        prs.save(filepath)
        print(f"[Done] PPT 已保存到: {filepath}")
        return filepath

    # ── 图片准备 ─────────────────────────────────────

    def _prepare_images(self, ppt_data: dict, keywords: list[str],
                        user_images: list[str] | None, style: dict | None,
                        pre_generated_cover: bytes | None = None,
                        image_analyses: list[dict] | None = None
                        ) -> tuple[bytes | None, list[bytes | None]]:
        """准备封面 + 内容页配图（用户图片优先，豆包补充）

        Args:
            pre_generated_cover: 与 Qwen 并行生成的封面图（若已有）
        Returns:
            (cover_image, slide_images)
        """
        slide_titles = [ppt_data["title"]] + [s["title"] for s in ppt_data["slides"]]
        cover_image = None
        slide_images: list[bytes | None] = [None] * len(ppt_data["slides"])

        # ── 用户图片匹配 ──
        user_map: dict[int, str] = {}
        if user_images:
            from .image_matcher import match_images_to_slides
            matched_cover, matched_slides = match_images_to_slides(
                slide_titles, user_images
            )
            if matched_cover:
                with open(matched_cover, "rb") as f:
                    cover_image = f.read()
                print(f"  [Image] 使用用户图片作为封面: {matched_cover}")
            for i, img_path in enumerate(matched_slides):
                if img_path is not None:
                    user_map[i] = img_path
                    with open(img_path, "rb") as f:
                        slide_images[i] = f.read()
                    print(f"  [Image] 第{i+1}页使用用户图片: {img_path}")

        # ── 豆包生成补充 ──
        if not settings.ark_available:
            remaining = sum(1 for v in slide_images if v is None)
            if remaining > 0:
                print(f"[Image] 未配置 ARK_API_KEY，{remaining} 页无配图")
            return cover_image, slide_images

        # 使用预生成封面（来自与 Qwen 并行的生成）
        if cover_image is None and pre_generated_cover is not None:
            cover_image = pre_generated_cover

        print("[Image] 开始补充配图（豆包 Seedream）...")

        if cover_image is None:
            print("  [Image] 正在生成封面配图...")
            prompt = _generate_cover_prompt(keywords, ppt_data["title"])
            cover_image = generate_image(prompt, size="2560x1440")

        # ── 内容页配图 ──
        need_gen = [
            (i, sd)
            for i, sd in enumerate(ppt_data["slides"])
            if slide_images[i] is None and not sd.get("tables")
        ]

        if need_gen:
            print(f"  [Image] 并发生成 {len(need_gen)} 张内容配图...")
            n_workers = min(len(need_gen), 4)
            with ThreadPoolExecutor(max_workers=n_workers) as pool:
                futures = {}
                for i, sd in need_gen:
                    prompt = _generate_slide_prompt(keywords, sd["title"])
                    future = pool.submit(generate_image, prompt, "1920x1920")
                    futures[future] = i
                for future in futures:
                    idx = futures[future]
                    try:
                        img = future.result()
                        if img:
                            slide_images[idx] = img
                    except Exception as e:
                        print(f"    [Image] 第{idx+1}页生成失败: {e}")

        ok = "OK" if cover_image else "--"
        n_ok = sum(1 for v in slide_images if v is not None)
        print(f"  [Image] 配图完成: 封面={ok}, 内容页={n_ok}/{len(ppt_data['slides'])}")

        return cover_image, slide_images

    # ── 权重分析 ───────────────────────────────────────

    @staticmethod
    def _compute_document_weight(doc_data: dict, analysis: dict) -> float:
        """文档数据丰富度评分"""
        n_tables = len(doc_data.get("tables", []))
        text_len = len(doc_data.get("raw_text", ""))
        n_data_points = len(analysis.get("data_points", []))
        return float(n_tables * 15 + text_len / 200 + n_data_points * 10)

    @staticmethod
    def _compute_image_weight(image_analyses: list[dict]) -> float:
        """图片内容丰富度评分"""
        if not image_analyses:
            return 0.0
        n_images = len(image_analyses)
        avg_richness = sum(
            a.get("content_richness", 5) for a in image_analyses
        ) / n_images
        n_key_elements = sum(
            len(a.get("key_elements", [])) for a in image_analyses
        )
        return float(n_images * 8 + avg_richness * 10 + n_key_elements * 5)

    @staticmethod
    def _determine_primary_source(doc_weight: float, image_weight: float) -> str:
        """确定主数据源: document / image / balanced"""
        if doc_weight > image_weight * 1.5:
            return "document"
        elif image_weight > doc_weight * 1.5:
            return "image"
        else:
            return "balanced"

    @staticmethod
    def _build_image_context(image_analyses: list[dict],
                             primary: str = "balanced") -> str:
        """构建图片分析上下文字符串"""
        lines = ["## 用户图片分析"]
        for a in image_analyses:
            desc = a.get("description", "")
            if not desc:
                continue
            lines.append(f"\n图片 ({a['image_path']}):")
            lines.append(f"- 内容: {desc[:120]}")
            if a.get("theme"):
                lines.append(f"- 主题: {a['theme']}")
            if a.get("key_elements"):
                lines.append(f"- 关键元素: {'、'.join(a['key_elements'][:5])}")
            if a.get("suggested_keywords"):
                lines.append(f"- 关键词: {'、'.join(a['suggested_keywords'][:3])}")
        if primary == "image":
            lines.append(f"\n## 硬性约束")
            lines.append(f"- 以上图片分析是文案的主要来源，文案需紧密围绕图片内容展开")
        return "\n".join(lines)

    # ── 文档上下文构建 ─────────────────────────────

    @staticmethod
    def _build_doc_context(doc_data: dict, analysis: dict) -> str:
        """构建文档上下文用于注入 prompt"""
        lines = []
        lines.append(f"## 文档背景")
        lines.append(f"文档: {doc_data['file_name']}")
        lines.append(f"类型: {doc_data['file_type']}")
        lines.append(f"摘要: {analysis.get('summary', '')}")
        if analysis.get("data_points"):
            lines.append(f"\n## 文档中的关键数据")
            for dp in analysis["data_points"]:
                lines.append(f"- {dp.get('name')}: {dp.get('value')} ({dp.get('context', '')})")
        lines.append(f"")
        lines.append(f"## 文档中的原始表格数据")
        for i, t in enumerate(doc_data.get("tables", [])):
            lines.append(f"\n表格{i+1}:")
            lines.append("| " + " | ".join(t["headers"]) + " |")
            lines.append("|" + "|".join(["---"] * len(t["headers"])) + "|")
            for row in t["rows"][:15]:
                lines.append("| " + " | ".join(row) + " |")
        lines.append(f"\n## 硬性约束")
        lines.append(f"- 上述表格数据是用户提供的原始数据，在生成 PPT 时必须完整保留，不得修改数值")
        lines.append(f"- 涉及这些数据时，在对应页面用 pipe table 呈现原始数据")
        lines.append(f"- 适合可视化的数据，在要点后用 pipe table 附上数据（使用原始数值）")
        return "\n".join(lines)
