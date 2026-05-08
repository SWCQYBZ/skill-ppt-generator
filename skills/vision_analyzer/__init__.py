"""图像分析工具 — 全局可复用的视觉分析 Skill

用法:
    from skills.vision_analyzer import analyze_image, analyze_images
"""
from .analyzer import analyze_image, analyze_images

__all__ = ["analyze_image", "analyze_images"]
