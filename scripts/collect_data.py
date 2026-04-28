#!/usr/bin/env python3
"""从 ocean-dock 采集今天的工作数据，按项目过滤，输出结构化 JSON。

用法:
    python collect_data.py [项目名1] [项目名2] ...
    python collect_data.py                    # 今天所有项目
    python collect_data.py airQA skill_engine  # 只看这两个项目
"""

from __future__ import annotations

import json
import re
import sys
from datetime import date, datetime

from ocean_dock.session_store import (
    extract_work_summary,
    list_all_sessions,
)

# 量化指标正则
_METRIC_PATTERNS: list[str] = [
    r'\d+(?:\.\d+)?%\s*(?:准确率|提升|下降)',
    r'(?:准确率|命中率|召回率)\s*(?:从|由)?\s*\d+(?:\.\d+)?%\s*(?:到|→|VS|vs)\s*\d+(?:\.\d+)?%',
    r'\d+(?:\.\d+)?%\s*(?:VS|vs)\s*\d+(?:\.\d+)?%',
    r'(?:耗时|延迟|用时|性能)\s*(?:减少|降低|缩短|提升|优化)\s*\d+(?:\.\d+)?%',
    r'(?:减少|降低|缩短|节省|提升|增加)\s*\d+(?:\.\d+)?%',
    r'(?:修复|解决|处理)\s*\d+\s*(?:个|项|处)',
    r'\d+\s*(?:ms|s|秒|分钟)\s*(?:延迟|耗时|响应)',
]


def _get_today() -> date:
    return datetime.now().date()


def _is_today_session(session) -> bool:
    """判断 session 是否是今天的。"""
    last_at = getattr(session, "_last_at", session.started_at)
    if last_at is None:
        return False
    return last_at.date() == _get_today()


def _has_substantive_work(summary: dict) -> bool:
    """判断 session 是否有实质性工作（过滤中断的、空的 session）。"""
    real_requests = [r for r in summary["user_requests"] if len(r) > 5]
    return len(real_requests) >= 1


def _extract_project_name(cwd: str) -> str:
    """从项目路径提取简短名称（取最后一段目录名）。"""
    from pathlib import Path
    parts = Path(cwd).parts
    return parts[-1] if parts else cwd


def _extract_metrics(all_text: str) -> list[str]:
    """从文本中提取量化指标。"""
    metrics: list[str] = []
    for pat in _METRIC_PATTERNS:
        metrics.extend(re.findall(pat, all_text))
    return list(dict.fromkeys(metrics))[:5]


def _summarize_session(session, summary: dict) -> dict:
    """将 session 数据提炼为日报条目。"""
    requests = summary["user_requests"]
    decisions = summary["decisions"]
    assistant_texts = summary["assistant_summaries"]

    # 主要工作描述：取第一条有意义的用户需求
    main_task = ""
    for req in requests:
        if len(req) > 10:
            main_task = req[:200]
            break
    if not main_task and assistant_texts:
        main_task = assistant_texts[0][:200]

    # 量化指标
    all_text = " ".join(requests + decisions + assistant_texts)
    metrics = _extract_metrics(all_text)

    # todo 进度
    todo_progress = ""
    if summary["todo_snapshots"]:
        last_snapshot = summary["todo_snapshots"][-1]
        completed = last_snapshot.count("[x]")
        total = last_snapshot.count("[") - completed
        if completed > 0:
            todo_progress = f"完成 {completed}/{completed + total} 项任务"

    return {
        "session_id": session.session_id[:8],
        "main_task": main_task,
        "metrics": metrics,
        "decisions": [d[:150] for d in decisions[:3] if len(d) > 15],
        "todo_progress": todo_progress,
        "issues": summary["errors_or_issues"][:3],
        "file_changes": len(summary["files_modified"]) + len(summary["files_created"]),
        "request_count": len(requests),
    }


def collect(project_filters: list[str] | None = None) -> dict:
    """采集今天的工作数据。

    Args:
        project_filters: 项目名过滤列表，支持模糊匹配。None 表示全部。

    Returns:
        结构化数据字典，包含 projects、total_sessions、filtered_sessions
    """
    all_sessions = list_all_sessions()
    today_sessions = [s for s in all_sessions if _is_today_session(s)]

    # 按项目分组
    projects: dict[str, list] = {}
    for session in today_sessions:
        proj_name = _extract_project_name(session.cwd)

        if project_filters:
            matched = any(
                f.lower() in proj_name.lower() or f.lower() in session.cwd.lower()
                for f in project_filters
            )
            if not matched:
                continue

        projects.setdefault(proj_name, []).append(session)

    result = {
        "date": _get_today().isoformat(),
        "projects": {},
        "total_sessions": len(today_sessions),
        "filtered_sessions": sum(len(v) for v in projects.values()),
    }

    for proj_name, sessions in projects.items():
        proj_data: dict = {"sessions": [], "work_items": [], "all_metrics": [], "all_issues": []}

        for session in sessions:
            summary = extract_work_summary(session.jsonl_path, session.cwd)
            if not _has_substantive_work(summary):
                continue

            item = _summarize_session(session, summary)
            proj_data["sessions"].append(item)
            proj_data["work_items"].append(item["main_task"])
            proj_data["all_metrics"].extend(item["metrics"])
            proj_data["all_issues"].extend(item["issues"])

        # 去重
        proj_data["all_metrics"] = list(dict.fromkeys(proj_data["all_metrics"]))[:10]
        proj_data["all_issues"] = list(dict.fromkeys(proj_data["all_issues"]))[:5]

        if proj_data["sessions"]:
            result["projects"][proj_name] = proj_data

    return result


def main() -> None:
    project_filters = sys.argv[1:] if len(sys.argv) > 1 else None
    data = collect(project_filters)
    print(json.dumps(data, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
