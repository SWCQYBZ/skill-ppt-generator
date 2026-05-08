"""通用的 Qwen API 客户端，支持 OpenAI 兼容模式"""

from openai import OpenAI
from config.settings import settings


def get_client() -> OpenAI:
    """获取配置好的 Qwen API 客户端"""
    return OpenAI(
        api_key=settings.QWEN_API_KEY,
        base_url=settings.QWEN_BASE_URL,
    )


def chat_stream(messages: list[dict], model: str | None = None):
    """流式调用 Qwen 对话模型"""
    client = get_client()
    response = client.chat.completions.create(
        model=model or settings.QWEN_MODEL,
        messages=messages,
        stream=True,
    )
    for chunk in response:
        delta = chunk.choices[0].delta if chunk.choices else None
        if delta and delta.content:
            yield delta.content


def chat(messages: list[dict], model: str | None = None, **kwargs) -> str:
    """非流式调用 Qwen 对话模型，返回完整内容"""
    client = get_client()
    response = client.chat.completions.create(
        model=model or settings.QWEN_MODEL,
        messages=messages,
        **kwargs,
    )
    return response.choices[0].message.content or ""
