"""图片视觉分析 — 调用 Qwen-VL 分析图片内容、主题、场景"""

import base64
import io
import json
import re
from concurrent.futures import ThreadPoolExecutor

from PIL import Image

from config.settings import settings
from utils.qwen_client import chat

VISION_PROMPT = """请详细分析这张图片，只返回 JSON（不要 ``` 包裹），包含以下字段：
- description: 详细描述图片中的场景、物体、人物、氛围（50-100字）
- key_elements: 关键视觉元素列表，如 ["笔记本电脑", "会议室", "数据图表"]
- theme: 图片的主题方向，一句话概括
- content_richness: 内容丰富度，1-10 的整数
- suggested_keywords: 建议用于 PPT 的关键词列表（3-5个）
- suggested_slide_type: 建议用于 PPT 的页面类型，只能是 "cover"、"content" 或 "closing" 之一"""


def _encode_image(image_path: str, max_size: int = 2048) -> str:
    """读取图片，缩放后编码为 base64（JPEG）"""
    with Image.open(image_path) as img:
        # RGBA → RGB
        if img.mode == "RGBA":
            bg = Image.new("RGB", img.size, (255, 255, 255))
            bg.paste(img, mask=img.split()[3])
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")

        # 等比缩放
        w, h = img.size
        if w > max_size or h > max_size:
            ratio = max_size / max(w, h)
            img = img.resize((int(w * ratio), int(h * ratio)), Image.LANCZOS)

        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=85)
        return base64.b64encode(buf.getvalue()).decode("utf-8")


def analyze_image(image_path: str, context_prompt: str = "") -> dict:
    """分析单张图片，返回结构化描述

    Args:
        image_path: 图片文件路径
        context_prompt: 上下文提示（如 PPT 主题），可选

    Returns:
        dict: {image_path, description, key_elements, theme,
               content_richness, suggested_keywords, suggested_slide_type}
    """
    fallback = {
        "image_path": image_path,
        "description": "",
        "key_elements": [],
        "theme": "",
        "content_richness": 5,
        "suggested_keywords": [],
        "suggested_slide_type": "content",
    }

    try:
        b64 = _encode_image(image_path)
    except Exception as e:
        print(f"  [Vision] 图片编码失败 {image_path}: {e}")
        return {**fallback, "description": f"[编码失败] {e}"}

    full_prompt = VISION_PROMPT
    if context_prompt:
        full_prompt = f"PPT 主题：{context_prompt}\n\n{VISION_PROMPT}"

    messages = [
        {
            "role": "user",
            "content": [
                {"type": "text", "text": full_prompt},
                {
                    "type": "image_url",
                    "image_url": {"url": f"data:image/jpeg;base64,{b64}"},
                },
            ],
        }
    ]

    try:
        raw = chat(messages, model=settings.QWEN_VL_MODEL)
        # 清理 markdown 代码块
        clean = re.sub(r"^```(?:json)?\s*", "", raw.strip(), flags=re.MULTILINE)
        clean = re.sub(r"\s*```$", "", clean.strip())
        data = json.loads(clean)
        return {
            "image_path": image_path,
            "description": data.get("description", ""),
            "key_elements": data.get("key_elements", []),
            "theme": data.get("theme", ""),
            "content_richness": int(data.get("content_richness", 5)),
            "suggested_keywords": data.get("suggested_keywords", []),
            "suggested_slide_type": data.get("suggested_slide_type", "content"),
        }
    except Exception as e:
        print(f"  [Vision] 分析失败 {image_path}: {e}")
        return {**fallback, "description": f"[分析失败] {e}"}


def analyze_images(
    image_paths: list[str], topic: str = "", max_workers: int = 4
) -> list[dict]:
    """批量分析多张图片（并行）

    Args:
        image_paths: 图片路径列表
        topic: PPT 主题提示
        max_workers: 并行数

    Returns:
        list[dict]: 每张图片的分析结果（与输入顺序一致）
    """
    if not image_paths:
        return []

    results: list[dict | None] = [None] * len(image_paths)

    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        future_map = {}
        for i, path in enumerate(image_paths):
            fut = pool.submit(analyze_image, path, topic)
            future_map[fut] = i

        for fut in future_map:
            idx = future_map[fut]
            try:
                results[idx] = fut.result()
            except Exception as e:
                results[idx] = {
                    "image_path": image_paths[idx],
                    "description": f"[分析异常] {e}",
                    "key_elements": [],
                    "theme": "",
                    "content_richness": 5,
                    "suggested_keywords": [],
                    "suggested_slide_type": "content",
                }

    return results
