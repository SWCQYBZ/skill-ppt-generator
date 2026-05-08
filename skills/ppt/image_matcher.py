"""图片-主题匹配：根据文件名关键词匹配 PPT 各页标题"""

import os
import re
from typing import Optional


def _extract_filename_keywords(filepath: str) -> list[str]:
    """从文件名中提取关键词"""
    name = os.path.splitext(os.path.basename(filepath))[0]
    # 按常见分隔符拆分
    parts = re.split(r'[_\-\s,，、.]+', name)
    keywords = [p for p in parts if len(p) >= 2]
    return keywords


def _match_score(slide_title: str, image_keywords: list[str]) -> int:
    """计算 slide 标题与图片关键词的匹配得分"""
    title_lower = slide_title.lower()
    score = 0
    for kw in image_keywords:
        kw_lower = kw.lower()
        if kw_lower in title_lower:
            score += 3  # 关键词直接出现在标题中，高分
        elif len(kw_lower) >= 2:
            # 检查是否有部分匹配（至少2个公共子串字符）
            common = set(kw_lower) & set(title_lower)
            if len(common) >= len(kw_lower) * 0.6:
                score += 1
    return score


def match_images_to_slides(
    slide_titles: list[str],
    image_paths: list[str],
) -> tuple[Optional[str], list[Optional[str]]]:
    """将用户图片匹配到各页

    返回 (cover_image, content_images):
        cover_image: 封面图片路径或 None
        content_images: 各页图片路径列表，None=需豆包生成
    """
    if not image_paths:
        return None, [None] * len(slide_titles)

    # 预处理：每张图片的关键词
    img_keywords = {p: _extract_filename_keywords(p) for p in image_paths}

    # 封面：匹配第0页（封面标题通常是整体主题）
    cover_title = slide_titles[0] if slide_titles else ""
    cover_scores = [
        (p, _match_score(cover_title, kw))
        for p, kw in img_keywords.items()
    ]
    cover_scores.sort(key=lambda x: -x[1])

    if cover_scores and cover_scores[0][1] >= 2:
        cover_image = cover_scores[0][0]
    else:
        cover_image = None

    # 内容页匹配
    content_images: list[Optional[str]] = []
    used_images: set[str] = set()

    # 如果有封面图，标记为已用
    if cover_image:
        used_images.add(cover_image)

    for title in slide_titles:
        # 跳过封面标题（第0页）
        if title == cover_title:
            content_images.append(None)
            continue

        # 对每个可用图片计算得分
        available = [p for p in image_paths if p not in used_images]
        if not available:
            # 所有图片已用完 → 剩余页用豆包
            content_images.append(None)
            continue

        scores = [
            (p, _match_score(title, img_keywords[p]))
            for p in available
        ]
        scores.sort(key=lambda x: -x[1])

        best_path, best_score = scores[0]
        if best_score >= 2:
            content_images.append(best_path)
            used_images.add(best_path)
        else:
            # 没找到好匹配 → 尝试复用已用过的图片中得分最高的
            all_scores = [
                (p, _match_score(title, img_keywords[p]))
                for p in image_paths
            ]
            all_scores.sort(key=lambda x: -x[1])
            if all_scores and all_scores[0][1] >= 2:
                content_images.append(all_scores[0][0])
            else:
                content_images.append(None)

    return cover_image, content_images
