"""全局配置管理，从 .env 加载环境变量"""

import os
from dotenv import load_dotenv

load_dotenv()


class Settings:
    # Qwen API（文案生成）
    QWEN_API_KEY: str = os.getenv("QWEN_API_KEY", "")
    QWEN_MODEL: str = os.getenv("QWEN_MODEL", "qwen-plus")
    QWEN_BASE_URL: str = "https://dashscope.aliyuncs.com/compatible-mode/v1"

    # ARK API（豆包 Seedream 文生图）
    ARK_API_KEY: str = os.getenv("ARK_API_KEY", "")
    ARK_BASE_URL: str = "https://ark.cn-beijing.volces.com/api/v3"
    ARK_MODEL: str = os.getenv("ARK_MODEL", "doubao-seedream-4-5-251128")

    # Qwen-VL（图片分析）
    QWEN_VL_MODEL: str = os.getenv("QWEN_VL_MODEL", "qwen-vl-max")

    # PPT
    PPT_OUTPUT_DIR: str = os.getenv("PPT_OUTPUT_DIR", "./output")

    # 用户上传文件根目录
    UPLOAD_ROOT: str = os.getenv("UPLOAD_ROOT",
                                  os.path.join(os.path.dirname(os.path.dirname(__file__)), "uploads"))

    @property
    def api_key_available(self) -> bool:
        return bool(self.QWEN_API_KEY) and self.QWEN_API_KEY != "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx"

    @property
    def ark_available(self) -> bool:
        return bool(self.ARK_API_KEY)


settings = Settings()
