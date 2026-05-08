# SKILLS 工具包

一套基于 Qwen 通义千问 API 的模块化技能工具集。

## 目录结构

```
SKILLS_工具包/
├── config/
│   └── settings.py         # 全局配置（从 .env 加载）
├── utils/
│   └── qwen_client.py      # Qwen API 统一客户端
├── skills/
│   └── ppt/                # 工具1：PPT 智能生成
│       ├── __init__.py
│       ├── __main__.py
│       ├── main.py         # CLI 入口
│       ├── generator.py    # Qwen 写文案 → 解析 → 生成 PPTX
│       └── styles.py       # 样式尺寸配置
├── .env                    # API Key 配置（已忽略版本管理）
├── .env.example
├── .gitignore
├── requirements.txt
└── README.md
```

## 快速开始

```bash
pip install -r requirements.txt
```

在 `.env` 中填入 Qwen API Key（阿里云百炼控制台获取）：

```
QWEN_API_KEY=sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
```

## 使用 PPT 工具

```bash
# 生成 PPT
python -m skills.ppt "2026年人工智能发展趋势"

# 指定输出路径
python -m skills.ppt "市场营销策略" -o "E:\桌面\my.pptx"

# 仅查看 Qwen 生成的文案（不生成文件）
python -m skills.ppt "项目总结" --plan-only
```

生成的 `.pptx` 文件默认保存在 `产出物/` 目录下。

## 扩展指南

在 `skills/` 下新建目录，参考 `ppt/` 的结构即可新增工具。
