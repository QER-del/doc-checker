"""Word (.docx) 原生批注（Comments）写入模块。

基于 python-docx 1.2+ 原生批注接口，在原文档对应普通段落或表格单元格的文字/图片位置
安全插入 Word 批注，绝不破坏原文档图片、表格与排版样式。
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

import docx
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from docx_checker import iter_document_paragraphs

COMMENT_AUTHOR = "AI质检助手"
COMMENT_INITIALS = "AI"
DEFAULT_MAX_COMMENTS = 200

# 批注过多时的优先级（数字越小越优先，防止超长文档写入上千条排版批注导致 Word 卡顿）
_GROUP_PRIORITY = {
    "错别字与语病": 1,
    "AI味与套话": 2,
    "标点规范": 3,
    "图文视觉": 4,
    "Word排版": 5,
}

_SEVERITY_PRIORITY = {
    "error": 1,
    "high": 1,
    "warning": 2,
    "medium": 2,
    "info": 3,
    "low": 3,
}

_SUB_CATEGORY_LABELS = {
    "font": "字体字号",
    "indent": "空格缩进",
    "spacing": "空行行距",
    "image": "图片图注",
    "table": "表格规范",
    "vision": "图文视觉",
}


def _select_prioritized_issues(
    issues: list[dict[str, Any]], max_comments: int = DEFAULT_MAX_COMMENTS
) -> list[dict[str, Any]]:
    """若待批注问题超过上限，按重要性优先保留语义/标点/视觉类问题，防止 Word 卡顿。"""
    if len(issues) <= max_comments:
        return list(issues)

    ranked = sorted(
        enumerate(issues),
        key=lambda pair: (
            _GROUP_PRIORITY.get(str(pair[1].get("group") or ""), 9),
            _SEVERITY_PRIORITY.get(str(pair[1].get("severity") or "medium").lower(), 5),
            pair[1].get("paragraph_index") if pair[1].get("paragraph_index") is not None else 999999,
            pair[0],
        ),
    )
    selected = [item for _, item in ranked[:max_comments]]
    selected.sort(
        key=lambda item: (
            item.get("paragraph_index") if item.get("paragraph_index") is not None else 999999
        )
    )
    return selected


def _locate_paragraph(
    all_entries: list[dict[str, Any]], issue: dict[str, Any]
) -> Paragraph | None:
    """根据 paragraph_index 或 original_text/snippet 精确定位目标段落（兼容普通段落与表格单元格）。"""
    if not all_entries:
        return None

    para_idx = issue.get("paragraph_index")
    original_text = str(issue.get("original_text") or "").strip()

    # 1. 优先按 1-based paragraph_index 定位
    if isinstance(para_idx, int) and 1 <= para_idx <= len(all_entries):
        candidate: Paragraph = all_entries[para_idx - 1]["paragraph"]
        # 如果有 original_text 且正好在该段，直接命中
        if not original_text or original_text in candidate.text:
            return candidate
        # 若该段不包含 original_text，先全文搜一次，找不到再退回该段
        for entry in all_entries:
            if original_text in entry["paragraph"].text:
                return entry["paragraph"]
        return candidate

    # 2. 若无段号，按 original_text 或 snippet 全文查找
    probe = original_text or str(issue.get("snippet") or "").strip().rstrip("…")
    if probe and not probe.startswith("["):
        for entry in all_entries:
            if probe in entry["paragraph"].text:
                return entry["paragraph"]

    # 3. 兜底挂到文档第 1 段
    return all_entries[0]["paragraph"]


def _select_anchor_runs(paragraph: Paragraph, original_text: str) -> list[Run]:
    """在目标段落中定位最精准的 Run 区间作为批注锚点，不拆分或破坏任何原有 Run 与图片。"""
    runs = list(paragraph.runs)
    if not runs:
        # 空段落（如连续空行提示）添加一个空 Run 作为合法锚点
        return [paragraph.add_run("")]

    if original_text:
        # 优先尝试单个 Run 内命中
        for r in runs:
            if original_text in r.text:
                return [r]

        # 跨多个 Run 命中：返回覆盖该片段的连续 Run 列表
        full_text = "".join(r.text for r in runs)
        start_pos = full_text.find(original_text)
        if start_pos != -1:
            end_pos = start_pos + len(original_text)
            matched_runs: list[Run] = []
            cursor = 0
            for r in runs:
                r_len = len(r.text)
                r_start = cursor
                r_end = cursor + r_len
                cursor = r_end
                if r_end > start_pos and r_start < end_pos:
                    matched_runs.append(r)
            if matched_runs:
                return matched_runs

    # 无 original_text（如 Word 排版或图片视觉审查）：优先锚定首个非空文字 Run，否则锚定首个 Run（如图片 Run）
    for r in runs:
        if r.text.strip():
            return [r]
    return [runs[0]]


def _format_comment_body(issue: dict[str, Any]) -> str:
    """按规范格式拼装批注正文：【问题类型】原因说明 \n修改建议：xxx。"""
    group = str(issue.get("group") or "").strip()
    raw_cat = str(issue.get("category") or "").strip()
    sub_label = _SUB_CATEGORY_LABELS.get(raw_cat, raw_cat)

    if group and sub_label and group != sub_label:
        issue_type = f"{group}·{sub_label}"
    else:
        issue_type = group or sub_label or "质检建议"

    reason = str(issue.get("reason") or "建议检查此处表达或格式。").strip()
    suggestion = str(issue.get("suggestion") or "").strip()
    caption_suggestion = str(issue.get("caption_suggestion") or "").strip()

    lines = [f"【{issue_type}】{reason}"]
    if suggestion:
        lines.append(f"修改建议：{suggestion}")
    if caption_suggestion:
        lines.append(f"建议图注：{caption_suggestion}")
    return "\n".join(lines)


def create_annotated_docx(
    source_path: Path,
    issues: list[dict[str, Any]],
    max_comments: int = DEFAULT_MAX_COMMENTS,
) -> bytes:
    """读取缓存原 .docx，按问题列表原地插入原生 Word 批注并返回字节流。"""
    document = docx.Document(str(source_path))
    all_entries = iter_document_paragraphs(document)

    target_issues = _select_prioritized_issues(issues, max_comments=max_comments)

    for issue in target_issues:
        paragraph = _locate_paragraph(all_entries, issue)
        if paragraph is None:
            continue

        original_text = str(issue.get("original_text") or "")
        anchor_runs = _select_anchor_runs(paragraph, original_text)
        comment_text = _format_comment_body(issue)

        try:
            document.add_comment(
                runs=anchor_runs,
                text=comment_text,
                author=COMMENT_AUTHOR,
                initials=COMMENT_INITIALS,
            )
        except Exception:
            # 单条批注异常时优雅跳过，避免影响整份文档导出
            continue

    out = io.BytesIO()
    document.save(out)
    return out.getvalue()
