#!/usr/bin/env python3
"""校验生成的日报 docx 是否符合模板格式规范。

校验项：
- 页面尺寸：A4 (21.0 x 29.7 cm)
- 页边距：左右 3.2cm，上下 2.5cm
- Heading 1：22pt 粗体
- Heading 2：16pt 粗体
- 必须包含三个章节：今日工作、需要的支持、明日计划
- 今日工作 >= 5 行（工作项，不含标题和项目名）
- 明日计划 >= 3 行

用法:
    python validate_docx.py <docx_path>
    # 返回 0=通过, 1=不通过
"""

from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

# 模板标准值（直接用 XML twip 单位，避免 python-docx 转换问题）
_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
_EXPECTED = {
    "pg_w": 11906,    # 21.0cm in twip
    "pg_h": 16838,    # 29.7cm in twip
    "m_left": 1800,   # 3.2cm in twip
    "m_right": 1800,  # 3.2cm in twip
    "m_top": 1440,    # 2.5cm in twip
    "m_bottom": 1440, # 2.5cm in twip
    "h1_size": 279400,  # 22pt in EMU (python-docx font.size 用 EMU)
    "h2_size": 203200,  # 16pt in EMU
}


def _read_sect_pr_twip(docx_path: str) -> dict:
    """直接从 docx zip 中读取 body sectPr 的 twip 值。"""
    with zipfile.ZipFile(docx_path) as z:
        with z.open("word/document.xml") as f:
            tree = ET.parse(f)
    body = tree.find(".//w:body", _NS)
    sect_pr = body.find("w:sectPr", _NS)
    if sect_pr is None:
        return {}
    pg_sz = sect_pr.find("w:pgSz", _NS)
    pg_mar = sect_pr.find("w:pgMar", _NS)
    result = {}
    if pg_sz is not None:
        result["pg_w"] = int(pg_sz.get(f"{{{_NS['w']}}}w", "0"))
        result["pg_h"] = int(pg_sz.get(f"{{{_NS['w']}}}h", "0"))
    if pg_mar is not None:
        for attr in ("left", "right", "top", "bottom"):
            result[f"m_{attr}"] = int(pg_mar.get(f"{{{_NS['w']}}}{attr}", "0"))
    return result


def validate(docx_path: str) -> list[str]:
    """校验 docx 格式，返回错误列表。空列表表示全部通过。"""
    errors: list[str] = []

    if not Path(docx_path).exists():
        return [f"文件不存在: {docx_path}"]

    # 页面设置：直接从 XML 读 twip 值
    sect = _read_sect_pr_twip(docx_path)
    if not sect:
        errors.append("未找到页面设置 (sectPr)")

    page_checks = [
        ("页面宽度", "pg_w", _EXPECTED["pg_w"]),
        ("页面高度", "pg_h", _EXPECTED["pg_h"]),
        ("左边距", "m_left", _EXPECTED["m_left"]),
        ("右边距", "m_right", _EXPECTED["m_right"]),
        ("上边距", "m_top", _EXPECTED["m_top"]),
        ("下边距", "m_bottom", _EXPECTED["m_bottom"]),
    ]
    for name, key, expected in page_checks:
        actual = sect.get(key)
        if actual is None or actual != expected:
            errors.append(f"{name}不匹配: 实际 {actual} twip != 期望 {expected} twip")

    # 样式校验：需要 python-docx 读取样式定义
    from docx import Document
    doc = Document(docx_path)
    h1_font = doc.styles["Heading 1"].font
    h2_font = doc.styles["Heading 2"].font

    if h1_font.size != _EXPECTED["h1_size"]:
        errors.append(f"Heading 1 字号不匹配: {h1_font.size} != {_EXPECTED['h1_size']}")
    if not h1_font.bold:
        errors.append("Heading 1 不是粗体")

    if h2_font.size != _EXPECTED["h2_size"]:
        errors.append(f"Heading 2 字号不匹配: {h2_font.size} != {_EXPECTED['h2_size']}")
    if not h2_font.bold:
        errors.append("Heading 2 不是粗体")

    # 章节完整性校验
    texts = [p.text.strip() for p in doc.paragraphs]
    for section in ("今日工作", "需要的支持", "明日计划"):
        if section not in texts:
            errors.append(f"缺少章节: {section}")

    # 行数校验
    if "今日工作" in texts and "需要的支持" in texts:
        work_start = texts.index("今日工作") + 1
        work_end = texts.index("需要的支持")
        # 只统计以 "(数字)" 开头的工作项，排除项目名称行
        work_items = [t for t in texts[work_start:work_end] if re.match(r"^\(\d+\)", t.strip())]
        if len(work_items) < 5:
            errors.append(f"今日工作仅 {len(work_items)} 行，要求 >= 5 行")

    if "明日计划" in texts:
        plan_start = texts.index("明日计划") + 1
        plan_items = [t for t in texts[plan_start:] if t]
        if len(plan_items) < 3:
            errors.append(f"明日计划仅 {len(plan_items)} 行，要求 >= 3 行")

    return errors


def main() -> None:
    if len(sys.argv) < 2:
        print("用法: python validate_docx.py <docx_path>")
        sys.exit(1)

    errors = validate(sys.argv[1])
    if errors:
        print("格式校验失败:")
        for e in errors:
            print(f"  - {e}")
        sys.exit(1)
    else:
        print("格式校验通过")
        sys.exit(0)


if __name__ == "__main__":
    main()
