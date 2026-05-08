"""文档解析工具 — 全局可复用的文档解析 Skill

用法:
    from skills.doc_parser import parse_document
    from skills.doc_parser.analyzer import analyze_document

    doc = parse_document("report.xlsx")
    analysis = analyze_document(doc)
"""

from .parser import parse_document
from .analyzer import analyze_document

__all__ = ["parse_document", "analyze_document"]
