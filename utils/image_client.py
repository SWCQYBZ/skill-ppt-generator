"""豆包 Seedream 文生图客户端 — 通过火山引擎 ARK API 调用"""

import base64
from io import BytesIO

from openai import OpenAI

from config.settings import settings


def get_client() -> OpenAI:
    return OpenAI(
        api_key=settings.ARK_API_KEY,
        base_url=settings.ARK_BASE_URL,
    )


def generate_image(prompt: str, size: str = "2560x1440") -> bytes | None:
    """调用豆包 Seedream 生成图片，返回图片字节数据

    Args:
        prompt: 图片描述词
        size: 尺寸，需 ≥ 3,686,400 像素。
              推荐: 2560x1440(16:9), 2048x2048(1:1)
    """
    client = get_client()

    full_prompt = (
        f"真实摄影，照片级画质，{prompt}。"
        f"风格：写实摄影，自然光影，细节清晰，色彩真实。"
    )

    try:
        response = client.images.generate(
            model=settings.ARK_MODEL,
            prompt=full_prompt,
            size=size,
            response_format="b64_json",
            n=1,
            extra_body={"watermark": False},
        )
        b64_data = response.data[0].b64_json
        return base64.b64decode(b64_data)

    except Exception as e:
        print(f"  [Image] 生成失败: {e}")
        return None
