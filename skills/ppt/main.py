"""PPT 生成工具 - CLI 入口"""

import argparse
import sys
import os

from .generator import PPTGenerator, SYSTEM_PROMPT
from utils.qwen_client import chat
from config.settings import settings


def main():
    parser = argparse.ArgumentParser(
        description="PPT 生成工具 - 支持文案生成、文档解析、用户传图",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 场景 2: 仅主题（豆包配图）
  python -m skills.ppt "2026年人工智能发展趋势"
  # 场景 2: 仅文档（豆包配图）
  python -m skills.ppt "销售数据分析" --from-file data.xlsx
  # 场景 3: 图片 + 主题（Qwen-VL 分析图片 -> 生成文案 -> 匹配配图）
  python -m skills.ppt "产品发布" --images ./照片1.jpg ./照片2.jpg
  # 场景 1: 文档 + 图片（权重分析 -> 主源驱动文案 -> 匹配配图）
  python -m skills.ppt "项目总结" --from-file report.docx --images *.jpg
  # 仅查看文案
  python -m skills.ppt "主题" --plan-only
        """,
    )

    parser.add_argument("topic", type=str, nargs="?", default="",
                        help="PPT 主题描述（若不传则需 --from-file）")
    parser.add_argument("--output", "-o", type=str, default=None,
                        help="输出文件路径 (默认: 产出物/<标题>.pptx)")
    parser.add_argument("--plan-only", action="store_true",
                        help="仅显示 Qwen 生成的文案，不生成文件")

    # 文档解析
    parser.add_argument("--from-file", "-f", type=str, default=None,
                        help="解析文档生成 PPT（支持 PDF/Excel/CSV/Docx）")

    # 用户图片
    parser.add_argument("--user-id", type=str, default=None,
                        help="用户ID，用于图片存储路径 uploads/{user_id}/")
    parser.add_argument("--images", type=str, nargs="+", default=None,
                        help="用户上传的图片路径列表")

    args = parser.parse_args()

    # 校验参数
    if not args.topic and not args.from_file:
        parser.error("需要指定主题 (topic) 或文档 (--from-file)")

    # 解决 Windows GBK 编码问题
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    try:
        if args.plan_only:
            topic = args.topic
            doc_context = ""

            if args.from_file:
                from skills.doc_parser import parse_document, analyze_document
                doc_data = parse_document(args.from_file)
                analysis = analyze_document(doc_data)
                topic = topic or analysis.get("suggested_topic", doc_data["file_name"])
                doc_context = _build_doc_context(doc_data, analysis)

            if not topic:
                topic = "未命名文档"

            messages = [
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": f"请为以下主题生成 PPT 文案：\n\n{topic}\n\n{doc_context}"},
            ]
            result = chat(messages, model="qwen-plus")
            print(result)
        else:
            gen = PPTGenerator()
            filepath = gen.generate(
                topic=args.topic,
                output_path=args.output,
                from_file=args.from_file,
                user_id=args.user_id,
                user_images=args.images,
            )
            print(f"\n[Output] 文件路径: {filepath}")

    except Exception as e:
        print(f"[Error] 生成失败: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)


def _build_doc_context(doc_data: dict, analysis: dict) -> str:
    """构建文档上下文用于注入 prompt"""
    lines = []
    lines.append(f"## 文档背景")
    lines.append(f"文档: {doc_data['file_name']}")
    lines.append(f"类型: {doc_data['file_type']}")
    lines.append(f"摘要: {analysis.get('summary', '')}")
    lines.append(f"")
    lines.append(f"## 文档中的原始数据")
    for i, t in enumerate(doc_data.get("tables", [])):
        lines.append(f"\n表格{i+1}:")
        lines.append("| " + " | ".join(t["headers"]) + " |")
        lines.append("|" + "|".join(["---"] * len(t["headers"])) + "|")
        for row in t["rows"][:15]:
            lines.append("| " + " | ".join(row) + " |")
    lines.append(f"\n## 约束")
    lines.append(f"- 上述表格数据是用户提供的原始数据，在生成 PPT 时必须完整保留，不得修改数值")
    lines.append(f"- 涉及这些数据时，在对应页面用 pipe table 呈现原始数据")
    lines.append(f"- 适合可视化的数据，在要点后用 pipe table 附上数据（用原始数据）")
    return "\n".join(lines)


if __name__ == "__main__":
    main()
