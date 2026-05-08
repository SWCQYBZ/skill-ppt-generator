"""PPT 花边排版查找 — 从 CSV 加载行业风格并匹配主题"""

import csv
import os
import re
from fnmatch import fnmatch

from pptx.dml.color import RGBColor

# ── 中文颜色名 → RGB ──────────────────────────────────────

COLOR_MAP: dict[str, RGBColor] = {
    "深蓝": RGBColor(0x1A, 0x3C, 0x6E),
    "蓝色": RGBColor(0x2E, 0x86, 0xDE),
    "浅蓝": RGBColor(0xAE, 0xCF, 0xEB),
    "蓝灰": RGBColor(0x4A, 0x5D, 0x72),
    "灰色": RGBColor(0x99, 0x99, 0x99),
    "银灰": RGBColor(0xC0, 0xC0, 0xC0),
    "银色": RGBColor(0xC0, 0xC0, 0xC0),
    "白色": RGBColor(0xFF, 0xFF, 0xFF),
    "黑色": RGBColor(0x00, 0x00, 0x00),
    "金色": RGBColor(0xC4, 0xA2, 0x5A),
    "红色": RGBColor(0xE7, 0x4C, 0x3C),
    "深红": RGBColor(0x8B, 0x00, 0x00),
    "橙色": RGBColor(0xF3, 0x9C, 0x12),
    "黄色": RGBColor(0xFF, 0xD7, 0x00),
    "浅黄": RGBColor(0xFF, 0xF8, 0xDC),
    "绿色": RGBColor(0x27, 0xAE, 0x60),
    "浅绿": RGBColor(0xAE, 0xE8, 0xC6),
    "蓝绿": RGBColor(0x17, 0xA2, 0xB8),
    "青色": RGBColor(0x00, 0xAF, 0xCC),
    "紫色": RGBColor(0x8E, 0x44, 0xAD),
    "紫红": RGBColor(0xC0, 0x3A, 0x8B),
    "粉色": RGBColor(0xFF, 0x99, 0xCC),
    "浅粉": RGBColor(0xFF, 0xD1, 0xDC),
    "棕色": RGBColor(0x8B, 0x6F, 0x47),
    "深棕": RGBColor(0x5D, 0x3A, 0x1A),
    "米色": RGBColor(0xF5, 0xF0, 0xE0),
    "米白": RGBColor(0xF8, 0xF5, 0xEE),
    "深灰": RGBColor(0x33, 0x33, 0x33),
    "褐色": RGBColor(0x8B, 0x69, 0x14),
    "浅棕": RGBColor(0xD2, 0xB4, 0x8C),
    "咖啡色": RGBColor(0x6F, 0x4E, 0x37),
    "蓝色渐变": RGBColor(0x2E, 0x86, 0xDE),
    "蓝紫渐变": RGBColor(0x6C, 0x5C, 0xE7),
    "蓝绿渐变": RGBColor(0x17, 0xA2, 0xB8),
    "红橙渐变": RGBColor(0xE7, 0x4C, 0x3C),
    "蓝灰渐变": RGBColor(0x4A, 0x5D, 0x72),
}

# ── 行业关键词映射（用于主题匹配） ────────────────────────

INDUSTRY_KEYWORDS: dict[str, list[str]] = {
    "商务汇报": ["商务", "汇报", "述职", "周报", "月报", "季度", "年度", "总结",
                 "报告", "商业", "业务", "战略", "规划", "运营", "业绩"],
    "科技/IT": ["科技", "IT", "互联网", "软件", "硬件", "数码", "编程", "技术",
                "计算机", "AI", "人工智能", "算法", "数据", "芯片", "程序",
                "开发", "系统", "网络", "云计算", "数字化", "智能"],
    "教育培训": ["教育", "培训", "课程", "教学", "学习", "课堂", "学生", "教师",
                 "讲座", "培训", "考试", "辅导", "知识"],
    "医疗/健康": ["医疗", "健康", "医药", "医院", "临床", "疾病", "治疗", "护理",
                  "养生", "保健", "药品", "医保", "康复"],
    "金融/投资": ["金融", "投资", "证券", "基金", "理财", "银行", "保险", "股市",
                  "资本", "融资", "股票", "债券", "资产"],
    "法律/咨询": ["法律", "律师", "合同", "诉讼", "合规", "咨询", "顾问", "条款",
                  "法规", "知识产权", "维权"],
    "创意/设计": ["创意", "设计", "艺术", "视觉", "UI", "UX", "平面", "广告",
                  "品牌", "创意", "美学"],
    "产品发布": ["产品", "发布", "新品", "上线", "推出", "发布会", "首发",
                 "产品发布"],
    "电商/营销": ["电商", "营销", "推广", "促销", "销售", "直播", "带货", "品牌",
                  "市场", "营销", "转化"],
    "环保/自然": ["环保", "自然", "生态", "绿色", "低碳", "可持续", "环境", "节能",
                  "减排", "林业", "海洋"],
    "文化/历史": ["文化", "历史", "传统", "国学", "古典", "文物", "博物馆", "非遗",
                  "考古", "文明"],
    "健身/运动": ["健身", "运动", "体育", "锻炼", "瑜伽", "跑步", "训练", "赛事",
                  "马拉松", "篮球", "足球", "游泳"],
    "餐饮/美食": ["餐饮", "美食", "餐厅", "饭店", "食品", "烹饪", "菜单", "食材",
                  "小吃", "菜系"],
    "旅游/户外": ["旅游", "旅行", "户外", "景点", "酒店", "度假", "行程", "机票",
                  "民宿", "风景"],
    "科学研究": ["科研", "研究", "实验", "论文", "科学", "实验室", "学术", "研发",
                 "课题", "探索"],
    "能源/新能源": ["能源", "新能源", "电力", "光伏", "风电", "电池", "充电", "电动",
                    "碳中和", "储能", "氢能"],
    "汽车/工业": ["汽车", "工业", "制造", "工厂", "机械", "自动化", "生产", "机床",
                  "半导体", "产业链"],
    "房地产": ["房地产", "地产", "楼盘", "房产", "物业", "买房", "卖房", "租房",
               "房价", "装修"],
    "公益/社会": ["公益", "慈善", "志愿者", "捐助", "扶贫", "环保", "社区", "社会",
                 "爱心"],
    "婚庆/节日": ["婚庆", "婚礼", "婚纱", "结婚", "庆典", "节日", "圣诞", "新年",
                 "端午", "中秋"],
    "儿童/教育": ["儿童", "少儿", "幼儿", "幼儿园", "早教", "亲子", "启蒙"],
    "娱乐/活动": ["娱乐", "活动", "演出", "综艺", "明星", "粉丝", "娱乐"],
    "政府/公共事务": ["政府", "政务", "政策", "公共", "行政", "公务员", "公文",
                     "十三五", "十四五", "两会"],
    "游戏/电竞": ["游戏", "电竞", "电玩", "手游", "网游", "英雄联盟", "王者",
                  "吃鸡", "游戏"],
    "宠物/动物": ["宠物", "动物", "猫", "狗", "宠物", "养宠", "兽医"],
    "农业/农产品": ["农业", "农产品", "种植", "养殖", "农民", "农村", "渔业", "畜牧"],
    "影视/传媒": ["影视", "电影", "电视", "传媒", "短视频", "视频", "综艺", "节目",
                 "媒体", "传播"],
    "时尚/美妆": ["时尚", "美妆", "化妆品", "护肤", "化妆", "穿搭", "时装", "美容"],
    "珠宝/奢侈品": ["珠宝", "奢侈品", "钻石", "手表", "首饰", "奢侈", "高定"],
    "音乐/演出": ["音乐", "演唱会", "演出", "乐队", "歌手", "乐器", "音乐会"],
    "航空/航天": ["航空", "航天", "飞机", "飞行", "火箭", "卫星", "空间站"],
    "交通/物流": ["交通", "物流", "运输", "快递", "配送", "出行", "交通"],
    "体育赛事": ["体育", "赛事", "比赛", "竞技", "运动会", "奥运", "世界杯"],
}

# ── CSV 路径 ──────────────────────────────────────────────

def _csv_path() -> str:
    """返回 PPT花边排版.csv 的绝对路径"""
    return os.path.join(
        os.path.dirname(os.path.dirname(os.path.dirname(__file__))),
        "PPT花边排版.csv",
    )


def load_styles() -> list[dict]:
    """加载 CSV 中的所有排版风格"""
    path = _csv_path()
    if not os.path.exists(path):
        print(f"  [Style] 未找到排版 CSV: {path}")
        return []
    with open(path, "r", encoding="utf-8-sig") as f:
        return [row for row in csv.DictReader(f) if row.get("行业/场景")]


def match_style(topic: str, keywords: list[str] | None = None) -> dict | None:
    """根据主题和关键词匹配最合适的排版风格

    匹配逻辑：
    1. 对每个行业，计算关键词命中数
    2. 取评分最高的行业
    3. 返回该行业的第一个风格配置
    """
    styles = load_styles()
    if not styles:
        return None

    # 构建行业列表（保持顺序，去重）
    seen: set[str] = set()
    industries: list[str] = []
    for s in styles:
        ind = s["行业/场景"]
        if ind not in seen:
            seen.add(ind)
            industries.append(ind)

    # 评分
    all_kw = topic.lower()
    if keywords:
        all_kw += " " + " ".join(keywords).lower()

    scores: list[tuple[int, str]] = []
    for ind in industries:
        kw_list = INDUSTRY_KEYWORDS.get(ind, [])
        score = sum(1 for kw in kw_list if kw.lower() in all_kw)
        if score > 0:
            scores.append((score, ind))

    if not scores:
        # 无匹配 → 使用第一个行业（一般是"商务汇报"）
        first_ind = industries[0]
    else:
        scores.sort(key=lambda x: -x[0])
        first_ind = scores[0][1]

    # 返回该行业的第一个风格配置
    for s in styles:
        if s["行业/场景"] == first_ind:
            return s

    return styles[0] if styles else None


# ── 颜色解析 ──────────────────────────────────────────────

def parse_color_ref(color_ref: str) -> tuple[RGBColor, RGBColor]:
    """解析颜色参考字符串，返回 (主色, 辅色)

    输入示例: "蓝灰/深蓝", "蓝色渐变/青色光效", "深蓝/金色"
    返回两个 RGBColor（若解析失败用默认蓝灰配色）
    """
    parts = re.split(r'[/／、\s]+', color_ref.strip())
    parts = [p for p in parts if p]

    def _resolve(name: str) -> RGBColor:
        name = name.strip()
        # 尝试精确匹配
        if name in COLOR_MAP:
            return COLOR_MAP[name]
        # 尝试部分匹配
        for key, color in COLOR_MAP.items():
            if key in name or name in key:
                return color
        return RGBColor(0x2E, 0x86, 0xDE)  # 默认蓝

    primary = _resolve(parts[0]) if parts else RGBColor(0x2E, 0x86, 0xDE)
    secondary = _resolve(parts[1]) if len(parts) > 1 else RGBColor(0x1A, 0x3C, 0x6E)
    return primary, secondary


# ── 排版指令解析 ──────────────────────────────────────────

def parse_layout(layout_str: str) -> list[str]:
    """解析位置布局，返回位置标签列表

    输入: "页眉页脚/标题下方" → ["页眉", "页脚", "标题下方"]
    输入: "左右边栏/角落" → ["左右边栏", "角落"]
    """
    parts = re.split(r'[/／、\s]+', layout_str.strip())
    result = []
    for p in parts:
        p = p.strip()
        if not p:
            continue
        if p == "页眉页脚":
            result.extend(["页眉", "页脚"])
        elif p == "四角":
            result.extend(["左上角", "右上角", "左下角", "右下角"])
        elif p == "角落":
            result.extend(["左上角", "右下角"])
        else:
            result.append(p)
    return result


def parse_elements(elem_str: str) -> list[str]:
    """解析元素类型字符串，返回元素类型列表"""
    parts = re.split(r'[/／、\s]+', elem_str.strip())
    return [p.strip() for p in parts if p.strip()]


if __name__ == "__main__":
    # 简单测试
    styles = load_styles()
    print(f"共加载 {len(styles)} 条风格配置\n")

    test_topics = [
        "2026年人工智能发展趋势",
        "全球新能源汽车市场分析",
        "小学语文教学方法探讨",
        "公司年度财务报告",
    ]
    for t in test_topics:
        s = match_style(t)
        if s:
            print(f"[{t}] → 行业: {s['行业/场景']}, 风格: {s['风格']}, 颜色: {s['颜色参考']}")
