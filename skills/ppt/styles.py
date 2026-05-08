"""PPT 基本样式配置"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor


# 尺寸（16:9 宽屏）
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

# 边距
MARGIN_LEFT = Inches(0.8)
CONTENT_WIDTH = SLIDE_WIDTH - MARGIN_LEFT - Inches(0.8)

# 颜色
COLOR_BG_DARK = RGBColor(0x1A, 0x3C, 0x6E)     # 封面底色（深蓝）
COLOR_BG_LIGHT = RGBColor(0xFF, 0xFF, 0xFF)     # 内页底色（白）
COLOR_ACCENT = RGBColor(0x2E, 0x86, 0xDE)        # 强调色
COLOR_TITLE = RGBColor(0xFF, 0xFF, 0xFF)          # 封面标题（白）
COLOR_SUBTITLE = RGBColor(0xCC, 0xD5, 0xE0)       # 封面副标题（浅灰）
COLOR_BODY = RGBColor(0x33, 0x33, 0x33)            # 正文字色
COLOR_SLIDE_TITLE = RGBColor(0x1A, 0x3C, 0x6E)    # 内页标题色

# 图表配色
CHART_COLORS = [
    RGBColor(0x2E, 0x86, 0xDE),   # 蓝
    RGBColor(0xE7, 0x4C, 0x3C),   # 红
    RGBColor(0x27, 0xAE, 0x60),   # 绿
    RGBColor(0xF3, 0x9C, 0x12),   # 橙
    RGBColor(0x8E, 0x44, 0xAD),   # 紫
    RGBColor(0x17, 0xA2, 0xB8),   # 青
]

# 表格颜色
TABLE_HEADER_BG = RGBColor(0x1A, 0x3C, 0x6E)      # 表头背景（深蓝）
TABLE_HEADER_TEXT = RGBColor(0xFF, 0xFF, 0xFF)     # 表头文字（白）
TABLE_BORDER = RGBColor(0xCC, 0xCC, 0xCC)          # 表格边框（灰）

# 字体
FONT = "微软雅黑"

# 字号
SIZE_COVER_TITLE = Pt(40)
SIZE_COVER_SUBTITLE = Pt(20)
SIZE_SLIDE_TITLE = Pt(28)
SIZE_BODY = Pt(18)
SIZE_SMALL = Pt(14)
