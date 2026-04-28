#!/usr/bin/env python3
"""根据采集的工作数据和模板变量生成 docx 日报文件。

模板中使用 {{变量名}} 作为占位符，脚本替换后输出。

模板中的占位符：
  {{work_items}}  — 今日工作内容（已带序号）
  {{support}}     — 需要的支持
  {{plan_items}}  — 明日计划

用法:
    python generate_docx.py <data.json> [--output <输出路径>] [--template <模板路径>]
"""

from __future__ import annotations

import json
import copy
import re
import shutil
import sys
from datetime import date
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 日报默认输出目录
_DEFAULT_OUTPUT_DIR = Path.home() / "Desktop" / "daily-report"
# 默认模板路径
_DEFAULT_TEMPLATE = Path(__file__).resolve().parent.parent / "templates" / "template.docx"


def generate_docx(data: dict, output_path: str | None = None,
                  template_path: str | None = None) -> str:
    """生成日报 docx 文件。

    Args:
        data: collect_data.py 输出的结构化数据
        output_path: 输出路径，默认 ~/Desktop/aispeech/日报/今日日报MMDD.docx
        template_path: 模板文件路径，默认使用内置模板

    Returns:
        生成的文件路径
    """
    tmpl = template_path or str(_DEFAULT_TEMPLATE)
    if not Path(tmpl).exists():
        raise FileNotFoundError(f"模板文件不存在: {tmpl}")

    # 构建替换内容
    work_items = _build_work_items(data)
    plan_items = _build_plan_items(data)
    support = "暂无"

    # 复制模板，在副本上替换
    if output_path is None:
        _DEFAULT_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        output_path = str(_DEFAULT_OUTPUT_DIR / f"今日日报{date.today().strftime('%m%d')}.docx")

    shutil.copy2(tmpl, output_path)
    doc = Document(output_path)

    # 替换模板变量，\n 拆成独立段落
    replacements = {
        "{{work_items}}": work_items,
        "{{support}}": support,
        "{{plan_items}}": plan_items,
    }

    body = doc.element.body
    all_p = list(body.findall(qn("w:p")))

    for p_elem in all_p:
        # 获取段落文本（合并所有 run）
        runs = p_elem.findall(".//" + qn("w:r"))
        full_text = ""
        for r in runs:
            t = r.find(qn("w:t"))
            if t is not None and t.text:
                full_text += t.text

        # 检查是否包含模板变量
        matched_var = None
        for var_name, var_value in replacements.items():
            if var_name in full_text:
                matched_var = (var_name, var_value)
                break

        if matched_var is None:
            continue

        var_name, var_value = matched_var
        lines = var_value.split("\n")

        # 完全替换整个段落及其内容
        # 先清空原有的 runs
        for r in runs:
            t = r.find(qn("w:t"))
            if t is not None:
                t.text = ""

        # 在第一个 run 中写入第一行（如果有多行，只写第一行）
        if runs:
            first_line = lines[0] if lines else ""
            # 处理 <<BOLD>> 标记
            if first_line.startswith("<<BOLD>>"):
                first_line = first_line[len("<<BOLD>>"):]
                rPr = runs[0].find(qn("w:rPr"))
                if rPr is None:
                    rPr = OxmlElement("w:rPr")
                    runs[0].insert(0, rPr)
                b_elem = OxmlElement("w:b")
                rPr.append(b_elem)
            first_t = runs[0].find(qn("w:t"))
            if first_t is not None:
                first_t.text = first_line

        # 删除后续 run（如果有）
        for i in range(1, len(runs)):
            t = runs[i].find(qn("w:t"))
            if t is not None:
                t.text = ""

        # 为后续行创建新段落（逆序插入，因为 addnext 总是紧跟 p_elem）
        if len(lines) > 1:
            ref_pPr = None
            pPr = p_elem.find(qn("w:pPr"))
            if pPr is not None:
                ref_pPr = copy.deepcopy(pPr)

            # 逆序插入，保证最终顺序与 lines 一致
            for line in reversed(lines[1:]):
                new_p = OxmlElement("w:p")
                if ref_pPr is not None:
                    new_p.append(copy.deepcopy(ref_pPr))
                new_r = OxmlElement("w:r")
                # 检查 <<BOLD>> 标记，设置加粗
                is_bold = line.startswith("<<BOLD>>")
                if is_bold:
                    line = line[len("<<BOLD>>"):]
                    rPr = OxmlElement("w:rPr")
                    b_elem = OxmlElement("w:b")
                    rPr.append(b_elem)
                    new_r.append(rPr)
                new_t = OxmlElement("w:t")
                new_t.text = line
                new_t.set(qn("xml:space"), "preserve")
                new_r.append(new_t)
                new_p.append(new_r)
                # 在当前段落后插入
                p_elem.addnext(new_p)

    doc.save(output_path)
    return output_path


def _strip_existing_number(text: str) -> str:
    """去掉 main_task 开头已有的序号，避免重复。"""
    return re.sub(r"^\s*[\(（]?\d+[）)]\s*", "", text)


def _build_work_items(data: dict) -> str:
    """构建今日工作内容，带序号。

    项目名用 <<BOLD>> 前缀标记，生成 docx 时会转为加粗段落。
    """
    lines: list[str] = []
    for proj_name, proj_data in data["projects"].items():
        lines.append(f"<<BOLD>>{proj_name}")
        # 收集所有有效工作项
        work_items = []
        for session in proj_data["sessions"]:
            text = session.get("main_task", "")
            if not text:
                continue
            text = _strip_existing_number(text)
            if not text:
                continue
            if len(text) > 200:
                text = text[:197] + "..."
            work_items.append(text)
        # 添加 metrics
        if proj_data.get("all_metrics"):
            metrics_text = "，".join(proj_data["all_metrics"])
            work_items.append(metrics_text)
        # 统一添加序号，从 1 开始，确保序号连续不重复，顺序为工作完成的先后顺序
        for idx in range(len(work_items)):
            item = work_items[idx]
            lines.append(f"({idx + 1}) {item}")
    return "\n".join(lines)


def _build_plan_items(data: dict) -> str:
    """构建明日计划内容，确保至少 3 条。"""
    suggestions: list[str] = []
    seen: set[str] = set()

    def _add(text: str) -> None:
        """去重添加。"""
        if text not in seen:
            seen.add(text)
            suggestions.append(text)

    # 优先使用 JSON 中提供的 tomorrow_plan
    if "tomorrow_plan" in data and data["tomorrow_plan"]:
        for item in data["tomorrow_plan"]:
            _add(item)
        if len(suggestions) >= 3:
            return "\n".join(suggestions[:7])

    for proj_name, proj_data in data["projects"].items():
        # 来源1：未解决的 issues
        for issue in proj_data.get("all_issues", [])[:2]:
            _add(f"[{proj_name}] 排查修复: {issue[:60]}")

        # 来源2：未完成的 todo
        for session in proj_data["sessions"]:
            progress = session.get("todo_progress", "")
            if "完成" in progress:
                nums = re.findall(r"\d+", progress)
                if len(nums) == 2 and nums[0] != nums[1]:
                    _add(f"[{proj_name}] 继续完成未完成任务 ({progress})")

        # 来源3：session 中提到的关键决策/待跟进事项
        for session in proj_data["sessions"]:
            for decision in session.get("decisions", [])[:1]:
                if len(decision) > 10:
                    _add(f"[{proj_name}] 跟进: {decision[:60]}")

        # 来源4：未完成的错误
        for error in proj_data.get("all_errors", [])[:1]:
            if len(error) > 10:
                _add(f"[{proj_name}] 解决遗留问题: {error[:60]}")

    # 兜底：基于项目名生成通用计划，确保至少 3 条
    while len(suggestions) < 3:
        for proj_name in data["projects"]:
            fallbacks = [
                f"[{proj_name}] 功能迭代优化",
                f"[{proj_name}] 代码质量与测试覆盖率提升",
                f"[{proj_name}] 性能优化与稳定性保障",
            ]
            for fb in fallbacks:
                if len(suggestions) >= 3:
                    break
                _add(fb)
            if len(suggestions) >= 3:
                break

    return "\n".join(suggestions[:5])


def main() -> None:
    if len(sys.argv) < 2:
        print("用法: python generate_docx.py <data.json> [--output <输出路径>] [--template <模板路径>]")
        sys.exit(1)

    data_path = sys.argv[1]
    output_path = None
    template_path = None

    if "--output" in sys.argv:
        idx = sys.argv.index("--output")
        if idx + 1 < len(sys.argv):
            output_path = sys.argv[idx + 1]

    if "--template" in sys.argv:
        idx = sys.argv.index("--template")
        if idx + 1 < len(sys.argv):
            template_path = sys.argv[idx + 1]

    with open(data_path) as f:
        data = json.load(f)

    path = generate_docx(data, output_path, template_path)
    print(f"日报已生成: {path}")


if __name__ == "__main__":
    main()
