"""视觉分析 CLI — 独立测试图片分析"""
import argparse
import json
import sys

from .analyzer import analyze_image, analyze_images


def main():
    parser = argparse.ArgumentParser(
        description="图片视觉分析 - 调用 Qwen-VL 分析图片内容"
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--image", type=str, default=None, help="单张图片路径")
    group.add_argument("--images", type=str, nargs="+", default=None, help="多张图片路径")
    parser.add_argument("--topic", type=str, default="", help="PPT 主题上下文")
    parser.add_argument("--json", action="store_true", help="JSON 格式输出")

    args = parser.parse_args()

    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    if args.image:
        result = analyze_image(args.image, args.topic)
        if args.json:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        else:
            print(f"图片: {result['image_path']}")
            print(f"描述: {result['description']}")
            print(f"主题: {result['theme']}")
            print(f"丰富度: {result['content_richness']}")
            print(f"关键元素: {', '.join(result['key_elements'])}")
            print(f"建议关键词: {', '.join(result['suggested_keywords'])}")
            print(f"建议页面: {result['suggested_slide_type']}")

    if args.images:
        results = analyze_images(args.images, args.topic)
        if args.json:
            print(json.dumps(results, ensure_ascii=False, indent=2))
        else:
            for r in results:
                print(f"\n{'='*40}")
                print(f"图片: {r['image_path']}")
                print(f"描述: {r['description']}")
                print(f"主题: {r['theme']}")
