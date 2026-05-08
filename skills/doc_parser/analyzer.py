"""文档分析：调用 Qwen 总结主题、提取关键数据点"""

from utils.qwen_client import chat
from config.settings import settings

ANALYZE_PROMPT = """你是一个文档分析师。分析以下文档内容，输出 JSON 格式的分析结果。

输出格式（严格 JSON，不要 markdown 代码块）：
{
    "title": "文档标题（简洁概括）",
    "summary": "2-3句话的核心内容摘要",
    "data_points": [
        {
            "name": "指标名称",
            "value": "具体数值（保持原文格式）",
            "context": "该数据的背景/上下文"
        }
    ],
    "suggested_topic": "建议的PPT主题",
    "key_insights": ["洞察1", "洞察2", "洞察3"]
}

约束：
- 只根据文档原文分析，不杜撰数据
- data_points 中的 value 保持原文格式，不修改数值
- 如果没有明显的量化数据，data_points 可以为空数组
- 最多提取 10 个最重要的数据点"""


def analyze_document(doc_data: dict) -> dict:
    """调用 Qwen 分析文档内容

    Args:
        doc_data: parser.py 输出的文档数据结构

    Returns:
        dict: 分析结果（title, summary, data_points, suggested_topic, key_insights）
    """
    # 构造分析用的文本（限制长度避免超出 token）
    text = doc_data.get("raw_text", "")
    tables_text = ""
    for i, t in enumerate(doc_data.get("tables", [])):
        tables_text += f"\n表格{i+1}: {' | '.join(t['headers'])}\n"
        for row in t["rows"][:20]:  # 每个表格最多取 20 行
            tables_text += " | ".join(row) + "\n"

    # 合并内容，限制总长度
    content = text + "\n" + tables_text
    max_chars = 8000
    if len(content) > max_chars:
        content = content[:max_chars] + "\n...（内容过长已截断）"

    messages = [
        {"role": "system", "content": ANALYZE_PROMPT},
        {"role": "user", "content": f"请分析以下文档内容：\n\n{content}"},
    ]

    try:
        raw = chat(messages, model=settings.QWEN_MODEL)
        # 清理可能的 markdown 代码块
        raw = raw.strip()
        if raw.startswith("```"):
            raw = raw.split("\n", 1)[1] if "\n" in raw else raw
            raw = raw.rsplit("```", 1)[0] if "```" in raw else raw
        raw = raw.strip()

        import json
        result = json.loads(raw)
    except Exception as e:
        print(f"  [Analyze] 分析失败: {e}，使用默认结构")
        result = {
            "title": doc_data.get("file_name", "未命名文档"),
            "summary": "文档解析完成，但智能分析失败",
            "data_points": [],
            "suggested_topic": doc_data.get("file_name", ""),
            "key_insights": [],
        }

    return result
