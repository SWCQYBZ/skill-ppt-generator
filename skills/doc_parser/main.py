"""doc_parser CLI 入口"""

import argparse
import json
import sys

from .parser import parse_document
from .analyzer import analyze_document


def main():
    parser = argparse.ArgumentParser(description="文档解析工具 - 解析 PDF/Excel/CSV/DOCX")
    parser.add_argument("--file", "-f", type=str, required=True, help="文件路径")
    parser.add_argument("--analyze", "-a", action="store_true", help="调用 Qwen 做智能分析")
    parser.add_argument("--json", "-j", action="store_true", help="以 JSON 格式输出")
    args = parser.parse_args()

    try:
        doc_data = parse_document(args.file)
        print(f"[OK] 解析完成: {doc_data['file_name']}")
        print(f"  类型: {doc_data['file_type']}")
        print(f"  文本: {len(doc_data['raw_text'])} 字")
        print(f"  表格: {len(doc_data['tables'])} 个")

        if args.analyze:
            print("[Qwen] 正在分析文档内容...")
            analysis = analyze_document(doc_data)
            print(f"\n  标题: {analysis.get('title', '')}")
            print(f"  摘要: {analysis.get('summary', '')}")
            print(f"  数据点: {len(analysis.get('data_points', []))} 个")
            for dp in analysis.get("data_points", []):
                print(f"    - {dp.get('name')}: {dp.get('value')} ({dp.get('context', '')})")

        if args.json:
            result = doc_data
            if args.analyze:
                result["analysis"] = analysis
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            print(json.dumps(result, ensure_ascii=False, indent=2))

    except Exception as e:
        print(f"[Error] 解析失败: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
