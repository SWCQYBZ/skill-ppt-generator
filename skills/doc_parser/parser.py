"""文档解析核心：PDF / Excel / CSV / DOCX → 统一数据结构"""

import csv
import os
import re

# ── 统一数据结构 ──────────────────────────────────────────

DOCUMENT_SCHEMA = {
    "file_type": "",       # pdf / xlsx / csv / docx
    "file_name": "",
    "raw_text": "",
    "tables": [],          # [{"headers": [...], "rows": [[...], ...], "source": "..."}]
    "original_data_preserved": True,
}


def parse_document(filepath: str) -> dict:
    """解析文档，返回统一结构化数据

    Args:
        filepath: 文件路径（支持 pdf, xlsx, csv, docx）

    Returns:
        dict: 统一数据结构
    """
    ext = os.path.splitext(filepath)[1].lower()
    file_name = os.path.basename(filepath)

    if ext == ".pdf":
        raw = _parse_pdf(filepath)
    elif ext == ".xlsx":
        raw = _parse_xlsx(filepath)
    elif ext == ".csv":
        raw = _parse_csv(filepath)
    elif ext == ".docx":
        raw = _parse_docx(filepath)
    else:
        raise ValueError(
            f"不支持的文件格式: {ext or '（空扩展名）'}（支持: pdf, xlsx, csv, docx），"
            f"文件: {file_name}"
        )

    raw["file_type"] = ext.lstrip(".")
    raw["file_name"] = file_name
    raw["original_data_preserved"] = True
    return raw


# ── PDF ──────────────────────────────────────────────────

def _parse_pdf(filepath: str) -> dict:
    """解析 PDF 文件（文字 + 表格）"""
    import pdfplumber

    result = {"raw_text": "", "tables": []}
    with pdfplumber.open(filepath) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text()
            if text:
                result["raw_text"] += f"\n--- 第{i+1}页 ---\n{text}"

            tables = page.extract_tables()
            for tbl in tables:
                if not tbl or len(tbl) < 2:
                    continue
                headers = [str(c).strip() if c else "" for c in tbl[0]]
                rows = [
                    [str(c).strip() if c else "" for c in row]
                    for row in tbl[1:]
                ]
                result["tables"].append({
                    "headers": headers,
                    "rows": rows,
                    "source": f"page_{i+1}",
                })
    return result


# ── Excel ─────────────────────────────────────────────────

def _parse_xlsx(filepath: str) -> dict:
    """解析 Excel .xlsx 文件"""
    from openpyxl import load_workbook

    result = {"raw_text": "", "tables": []}
    wb = load_workbook(filepath, read_only=True, data_only=True)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        result["raw_text"] += f"\n--- Sheet: {sheet_name} ---\n"

        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            continue

        # 尝试将数据拆分为表格
        current_table = None
        for row in all_rows:
            clean = [str(c).strip() if c is not None else "" for c in row]
            line = " | ".join(clean)
            result["raw_text"] += line + "\n"

            # 跳完全空行
            if all(v == "" for v in clean):
                if current_table and len(current_table["rows"]) > 1:
                    result["tables"].append(current_table)
                current_table = None
                continue

            # 如果还没有 header 或遇到非空行
            if current_table is None:
                current_table = {"headers": clean, "rows": [], "source": f"sheet:{sheet_name}"}
            else:
                current_table["rows"].append(clean)

        if current_table and len(current_table["rows"]) > 1:
            result["tables"].append(current_table)

    wb.close()
    return result


# ── CSV ───────────────────────────────────────────────────

def _parse_csv(filepath: str) -> dict:
    """解析 CSV 文件"""
    result = {"raw_text": "", "tables": []}
    with open(filepath, "r", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        rows = list(reader)

    if not rows:
        return result

    headers = [c.strip() for c in rows[0]]
    data_rows = [[c.strip() for c in row] for row in rows[1:]]
    result["raw_text"] = "\n".join([" | ".join(row) for row in rows])
    result["tables"].append({
        "headers": headers,
        "rows": data_rows,
        "source": "csv",
    })
    return result


# ── DOCX ──────────────────────────────────────────────────

def _parse_docx(filepath: str) -> dict:
    """解析 Word .docx 文件"""
    from docx import Document

    result = {"raw_text": "", "tables": []}
    doc = Document(filepath)

    # 段落文字
    for para in doc.paragraphs:
        if para.text.strip():
            result["raw_text"] += para.text.strip() + "\n"

    # 表格
    for i, tbl in enumerate(doc.tables):
        headers = [cell.text.strip() for cell in tbl.rows[0].cells]
        rows = [
            [cell.text.strip() for cell in row.cells]
            for row in tbl.rows[1:]
        ]
        result["tables"].append({
            "headers": headers,
            "rows": rows,
            "source": f"table_{i+1}",
        })

    return result


# ── 简单 CLI 测试 ─────────────────────────────────────────

if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("用法: python parser.py <文件路径>")
        sys.exit(1)
    result = parse_document(sys.argv[1])
    print(f"文件类型: {result['file_type']}")
    print(f"文件名: {result['file_name']}")
    print(f"文本长度: {len(result['raw_text'])} 字")
    print(f"表格数: {len(result['tables'])}")
    for i, t in enumerate(result["tables"]):
        print(f"  表格{i+1}: {len(t['headers'])}列 × {len(t['rows'])}行")
