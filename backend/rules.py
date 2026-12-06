"""硬规则文本与排版质检模块。

使用正则表达式检测中文文本中常见的标点混用、直引号未转弯引号以及多余空行等问题。
"""

from __future__ import annotations

import re
from typing import Any

# 中文字符范围（基本汉字 + 扩展常用区）
CJK_CHAR = r"[\u4e00-\u9fff]"

# 英文标点在中文语境下混用的正则规则
_PUNCT_CONTEXT_WINDOW = 3
_STOP_CHARS = set(',.?()"\'\n\r')


def _build_context_snippet(text: str, start: int, end: int, replacement: str) -> tuple[str, str]:
    """提取带少量上下文的原文片段及对应修改建议，避开相邻英文标点以防一键替换冲突。"""
    ctx_start = start
    while ctx_start > max(0, start - _PUNCT_CONTEXT_WINDOW):
        if text[ctx_start - 1] in _STOP_CHARS:
            break
        ctx_start -= 1

    ctx_end = end
    while ctx_end < min(len(text), end + _PUNCT_CONTEXT_WINDOW):
        if text[ctx_end] in _STOP_CHARS:
            break
        ctx_end += 1

    original_snippet = text[ctx_start:ctx_end]
    suggested_snippet = text[ctx_start:start] + replacement + text[end:ctx_end]
    return original_snippet, suggested_snippet


def _is_inside_url(text: str, pos: int) -> bool:
    """粗略判断指定位置是否位于 URL 中，避免误报链接里的标点。"""
    line_start = text.rfind("\n", 0, pos) + 1
    line_end = text.find("\n", pos)
    if line_end == -1:
        line_end = len(text)
    line = text[line_start:line_end]
    rel_pos = pos - line_start
    for m in re.finditer(r"https?://\S+|www\.\S+", line):
        if m.start() <= rel_pos < m.end():
            return True
    return False


def check_hard_rules(text: str) -> list[dict[str, Any]]:
    """对输入文本执行硬规则质检，返回问题列表。

    每条问题包含：
    - category: 问题分类
    - severity: 严重程度（high / medium / low）
    - original_text: 与原文完全一致的片段
    - suggestion: 修改建议（可直接替换 original_text）
    - reason: 问题描述与原因
    """
    if not text:
        return []

    issues: list[dict[str, Any]] = []
    seen_spans: set[tuple[int, int, str]] = set()

    def add_issue(
        start: int,
        end: int,
        category: str,
        severity: str,
        original_text: str,
        suggestion: str,
        reason: str,
    ) -> None:
        key = (start, end, category)
        if key in seen_spans:
            return
        seen_spans.add(key)
        issues.append(
            {
                "category": category,
                "severity": severity,
                "original_text": original_text,
                "suggestion": suggestion,
                "reason": reason,
            }
        )

    # 1. 检测中文里混用的英文逗号 (,)
    comma_pattern = re.compile(rf"(?<={CJK_CHAR}),|,(?={CJK_CHAR})")
    for m in comma_pattern.finditer(text):
        if _is_inside_url(text, m.start()):
            continue
        orig, sugg = _build_context_snippet(text, m.start(), m.end(), "，")
        add_issue(
            m.start(),
            m.end(),
            category="标点规范",
            severity="medium",
            original_text=orig,
            suggestion=sugg,
            reason="中文语句中混用了英文半角逗号「,」，应统一改为中文全角逗号「，」。",
        )

    # 2. 检测中文里混用的英文句号 (.)
    # 排除省略号 (...) 以及小数/版本号/英文缩写（前后紧跟数字或英文字母）
    period_pattern = re.compile(rf"(?<={CJK_CHAR})(?<!\.)\.(?!\.)(?![0-9A-Za-z])")
    for m in period_pattern.finditer(text):
        if _is_inside_url(text, m.start()):
            continue
        orig, sugg = _build_context_snippet(text, m.start(), m.end(), "。")
        add_issue(
            m.start(),
            m.end(),
            category="标点规范",
            severity="medium",
            original_text=orig,
            suggestion=sugg,
            reason="中文语句末尾混用了英文半角句号「.」，应改为中文全角句号「。」。",
        )

    # 3. 检测中文里混用的英文问号 (?)
    question_pattern = re.compile(rf"(?<={CJK_CHAR})\?|\?(?={CJK_CHAR})")
    for m in question_pattern.finditer(text):
        if _is_inside_url(text, m.start()):
            continue
        orig, sugg = _build_context_snippet(text, m.start(), m.end(), "？")
        add_issue(
            m.start(),
            m.end(),
            category="标点规范",
            severity="medium",
            original_text=orig,
            suggestion=sugg,
            reason="中文语句中混用了英文半角问号「?」，应改为中文全角问号「？」。",
        )

    # 4. 检测中文里混用的英文括号 ()
    # 4a. 优先匹配成对且内部包含中文（或紧邻中文）的英文括号
    covered_paren_positions: set[int] = set()
    paired_paren_pattern = re.compile(rf"\(([^()\n]*{CJK_CHAR}[^()\n]*)\)")
    for m in paired_paren_pattern.finditer(text):
        if _is_inside_url(text, m.start()):
            continue
        covered_paren_positions.add(m.start())
        covered_paren_positions.add(m.end() - 1)
        inner = m.group(1)
        add_issue(
            m.start(),
            m.end(),
            category="标点规范",
            severity="medium",
            original_text=m.group(0),
            suggestion=f"（{inner}）",
            reason="中文内容使用了英文半角括号「()」，建议统一改为中文全角括号「（）」。",
        )

    # 4b. 兜底匹配单个紧邻中文的英文括号
    single_paren_pattern = re.compile(rf"(?<={CJK_CHAR})[()]|[()](?={CJK_CHAR})")
    for m in single_paren_pattern.finditer(text):
        if m.start() in covered_paren_positions or _is_inside_url(text, m.start()):
            continue
        ch = m.group(0)
        zh_ch = "（" if ch == "(" else "）"
        orig, sugg = _build_context_snippet(text, m.start(), m.end(), zh_ch)
        add_issue(
            m.start(),
            m.end(),
            category="标点规范",
            severity="medium",
            original_text=orig,
            suggestion=sugg,
            reason=f"中文语境下混用了英文半角括号「{ch}」，应改为中文全角括号「{zh_ch}」。",
        )

    # 5. 检测未转为中文弯引号的直引号 ("")
    # 5a. 成对直引号（同一行内）
    covered_quote_positions: set[int] = set()
    paired_quote_pattern = re.compile(r'"([^"\n]+)"')
    for m in paired_quote_pattern.finditer(text):
        if _is_inside_url(text, m.start()):
            continue
        inner = m.group(1)
        # 只要引号内包含中文，或引号紧邻中文，就判定为中文排版中未转换的直引号
        has_cjk_inside = bool(re.search(CJK_CHAR, inner))
        left_is_cjk = m.start() > 0 and bool(re.match(CJK_CHAR, text[m.start() - 1]))
        right_is_cjk = m.end() < len(text) and bool(re.match(CJK_CHAR, text[m.end()]))
        if not (has_cjk_inside or left_is_cjk or right_is_cjk):
            continue
        covered_quote_positions.add(m.start())
        covered_quote_positions.add(m.end() - 1)
        add_issue(
            m.start(),
            m.end(),
            category="引号规范",
            severity="low",
            original_text=m.group(0),
            suggestion=f"“{inner}”",
            reason="中文排版中使用了英文直引号「\"\"」，应转换为中文弯引号「“”」。",
        )

    # 5b. 兜底匹配成对空直引号 "" 或孤立直引号 "
    unmatched_quote_pattern = re.compile(r'""|"')
    for m in unmatched_quote_pattern.finditer(text):
        if m.start() in covered_quote_positions or _is_inside_url(text, m.start()):
            continue
        left_char = text[m.start() - 1] if m.start() > 0 else ""
        right_char = text[m.end()] if m.end() < len(text) else ""
        if not (re.match(CJK_CHAR, left_char) or re.match(CJK_CHAR, right_char)):
            continue
        if m.group(0) == '""':
            orig, sugg = _build_context_snippet(text, m.start(), m.end(), "“”")
            reason = "存在未转换为中文弯引号的英文直引号「\"\"」，建议改为「“”」。"
        else:
            replacement = "”" if re.match(CJK_CHAR, left_char) and not re.match(CJK_CHAR, right_char) else "“"
            orig, sugg = _build_context_snippet(text, m.start(), m.end(), replacement)
            reason = "存在未转换为中文弯引号的英文直引号「\"」，建议替换为对应的中文弯引号。"
        add_issue(
            m.start(),
            m.end(),
            category="引号规范",
            severity="low",
            original_text=orig,
            suggestion=sugg,
            reason=reason,
        )

    # 6. 检测连续超过两行的多余空行（3个及以上连续换行，即段落间超过1个空行/连续2个及以上空行）
    blank_lines_pattern = re.compile(r"(?:\r?\n[ \t]*){3,}")
    for m in blank_lines_pattern.finditer(text):
        newline_count = m.group(0).count("\n")
        blank_line_count = newline_count - 1
        add_issue(
            m.start(),
            m.end(),
            category="排版规范",
            severity="low",
            original_text=m.group(0),
            suggestion="\n\n",
            reason=f"检测到连续 {blank_line_count} 行多余空行，建议精简为单个空行以保持版面紧凑。",
        )

    return issues
