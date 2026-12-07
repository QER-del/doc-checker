"""基于 DeepSeek API 的 AI 文本质检服务模块。

支持两种检测模式：
- quick（快速抽检）：长文档按段落切分后，采用首、中、尾均匀抽样（最多 4 块）并发检测，省时省费；
- full（全量检测）：将整篇长文档按约 2500 字切块，使用 asyncio 并发（限制并发数 4）全量深查并汇总。
"""

from __future__ import annotations

import asyncio
import json
import os
import re
from pathlib import Path
from typing import Any, Literal

from dotenv import load_dotenv
from openai import AsyncOpenAI

# 固定从 backend/.env 加载环境变量，避免受启动目录影响
_ENV_PATH = Path(__file__).resolve().parent / ".env"
load_dotenv(dotenv_path=_ENV_PATH)

# 长文档分段与并发控制配置
CHUNK_MAX_CHARS = 2500
QUICK_MAX_CHUNKS = 4
FULL_MAX_CONCURRENCY = 4

CheckMode = Literal["quick", "full"]

SYSTEM_PROMPT = """你是一位经验丰富的中文资深编辑与文字润色专家，擅长挑出错别字、语病，以及一眼识别并改写生硬的“AI 味/官话套话”。

请对用户提供的中文文稿进行全面质检，并严格按照以下 JSON 格式输出结果（不要输出任何 Markdown 代码块或额外解释文字）：
{
  "ai_flavor_score": 0到100之间的整数,
  "ai_flavor_comment": "一句犀利、自然、切中要害的总评（不超过60字）",
  "issues": [
    {
      "category": "错别字" | "语病" | "AI味/官话",
      "severity": "high" | "medium" | "low",
      "original_text": "必须与原文逐字完全一致的片段（用于前端精准高亮和原位替换）",
      "reason": "简明扼要地指出原句存在的问题",
      "advice": "面向用户的修改思路与优化方向说明（仅供展示阅读，绝不直接写入正文）",
      "replacement_text": "可直接原位替换 original_text 的最终成品句子；若缺真实数据无法直接代写，必须返回空字符串 \"\""
    }
  ]
}

评分与检测要求：
1. ai_flavor_score（0-100）：
   - 0-30：人味十足、表达具体自然、有个人风格；
   - 31-65：略带模板腔或部分空话套话，有优化空间；
   - 66-100：AI 味或官话套话浓重（如大量使用“赋能、抓手、总而言之、值得注意的是、综上所述、构建新格局、注入强劲动能、显著提升、不可或缺”等空泛表达或排比套话）。
2. 问题分类（category 只能取以下三类之一）：
   - "错别字"：同音字误用、形近字错误、多字漏字、成语用字错误等（severity 通常为 "high"）。
   - "语病"：搭配不当、成分残缺、语序混乱、逻辑不通、句式杂糅、指代不明等（severity 通常为 "high" 或 "medium"）。
   - "AI味/官话"：假大空套话、翻译腔、公文黑话、过度铺垫、缺乏细节的宏大叙事（severity 通常为 "medium" 或 "low"）。
3. 严格约束（极其重要！）：
   - original_text 必须是原文中连续出现的真实子串，不能改写、不能省略、不能自己拼凑；长度控制在 4 到 60 字左右。
   - advice 与 replacement_text 必须彻底分离：
     * advice 写给用户看，例如：“原句偏笼统，建议将项目成果与目标岗位职责逐条对应，并补充量化指标”。
     * replacement_text 必须是**可直接原位替换 original_text 的成品文本**，保持与原文一致的文风、人称和相近字数（简历/正式文稿尤其注意字数相近，避免撑爆排版）。
     * 严禁在 replacement_text 中出现“建议……”、“请……”、“把……对上”、“标出……”、“增加……”、“补充……”等指导性祈使句！
     * 严禁在 replacement_text 中包含 `[补充数据]`、`[XX%]`、`XXX`、`某某` 等占位符！如果某条问题确实需要用户补充真实经历或数据才能写好，请把优化方向写在 advice 里，并将 replacement_text 严格设为 ""（空字符串）。
   - 不要重复报告标点混用、直引号或空行等纯排版问题（这些已有硬规则处理）。
   - 如果文章质量很好、没有明显问题，issues 返回空数组 []。
"""

_ALLOWED_CATEGORIES = {"错别字", "语病", "AI味/官话"}
_ALLOWED_SEVERITIES = {"high", "medium", "low"}

# 识别指导性口吻或占位符的拦截正则，防止非成品话术混入 replacement_text
_INSTRUCTIONAL_PREFIX_RE = re.compile(
    r"^(?:建议|请|把|标出|增加|补充|改为|修改为|替换为|删除|去掉|尝试|可以|不妨|应该|需要|此处|这里|原句)"
)
_PLACEHOLDER_RE = re.compile(
    r"\[[^\]]{1,20}\]|【[^】]{1,20}】|(?<![A-Za-z])(?:XXX+|XX%|N%)(?![A-Za-z])"
)


def _sanitize_replacement_text(text: str, original_text: str) -> str:
    """校验 replacement_text 是否为可直接写入正文的成品文本，拦截指导性口吻与占位符。"""
    cleaned = (text or "").strip()
    if not cleaned or cleaned == original_text.strip():
        return ""
    if _INSTRUCTIONAL_PREFIX_RE.match(cleaned):
        return ""
    if _PLACEHOLDER_RE.search(cleaned):
        return ""
    return cleaned


def _get_async_client() -> AsyncOpenAI:
    """初始化 DeepSeek AsyncOpenAI 兼容客户端。"""
    load_dotenv(dotenv_path=_ENV_PATH, override=False)
    api_key = os.getenv("DEEPSEEK_API_KEY", "").strip()
    if not api_key:
        raise ValueError(
            f"未找到 DEEPSEEK_API_KEY，请在 {_ENV_PATH} 中配置 DEEPSEEK_API_KEY=你的密钥"
        )
    return AsyncOpenAI(
        api_key=api_key,
        base_url="https://api.deepseek.com",
    )


def split_text_into_chunks(text: str, max_chars: int = CHUNK_MAX_CHARS) -> list[str]:
    """按段落将长文本切分为约 max_chars 字的文本块，尽量保持段落与句子完整。"""
    if len(text) <= max_chars:
        return [text]

    paragraphs = text.split("\n")
    chunks: list[str] = []
    current_parts: list[str] = []
    current_len = 0

    def _flush() -> None:
        nonlocal current_parts, current_len
        if current_parts:
            chunk_str = "\n".join(current_parts).strip()
            if chunk_str:
                chunks.append(chunk_str)
            current_parts = []
            current_len = 0

    for para in paragraphs:
        p_len = len(para)
        if p_len > max_chars:
            _flush()
            sentences = re.split(r"(?<=[。！？!?\.])", para)
            buf = ""
            for sent in sentences:
                if not sent:
                    continue
                if len(sent) > max_chars:
                    if buf:
                        chunks.append(buf)
                        buf = ""
                    for i in range(0, len(sent), max_chars):
                        chunks.append(sent[i : i + max_chars])
                elif len(buf) + len(sent) > max_chars:
                    if buf:
                        chunks.append(buf)
                    buf = sent
                else:
                    buf += sent
            if buf:
                chunks.append(buf)
            continue

        added_len = p_len + (1 if current_parts else 0)
        if current_len + added_len > max_chars:
            _flush()
        current_parts.append(para)
        current_len += p_len + (1 if len(current_parts) > 1 else 0)

    _flush()
    return chunks or [text[:max_chars]]


def select_chunks_for_mode(
    chunks: list[str],
    mode: CheckMode = "quick",
    quick_max_chunks: int = QUICK_MAX_CHUNKS,
) -> list[str]:
    """根据检测模式选择待送检的分块：
    - quick：首、中、尾均匀抽样（最多 4 块）
    - full：保留全部分块
    """
    if mode == "full" or len(chunks) <= quick_max_chunks:
        return chunks
    total = len(chunks)
    indices = sorted(
        {round(i * (total - 1) / (quick_max_chunks - 1)) for i in range(quick_max_chunks)}
    )
    return [chunks[i] for i in indices]


def _normalize_ai_result(raw: dict[str, Any], source_text: str) -> dict[str, Any]:
    """校验并清洗模型返回的 JSON，确保结构稳定且 original_text 可在原文中匹配。"""
    raw_score = raw.get("ai_flavor_score", 0)
    try:
        score = int(round(float(raw_score)))
    except (TypeError, ValueError):
        score = 0
    score = max(0, min(100, score))

    comment = str(raw.get("ai_flavor_comment") or "整体表达较为自然。").strip()

    cleaned_issues: list[dict[str, Any]] = []
    seen_originals: set[tuple[str, str]] = set()
    for item in raw.get("issues") or []:
        if not isinstance(item, dict):
            continue
        original_text = str(item.get("original_text") or "")
        raw_advice = str(item.get("advice") or item.get("suggestion") or "").strip()
        raw_replacement = str(item.get("replacement_text") or "").strip()
        reason = str(item.get("reason") or "").strip()
        if not original_text:
            continue
        if original_text not in source_text:
            continue

        # 严格校验成品替换句，拦截指导性口吻和占位符
        replacement_text = _sanitize_replacement_text(raw_replacement, original_text)
        advice = raw_advice or reason or "建议结合具体上下文优化此处表达。"
        # 如果既没有有效替换句，也没有独立建议，跳过无效项
        if not replacement_text and not advice:
            continue

        category = str(item.get("category") or "AI味/官话").strip()
        if category not in _ALLOWED_CATEGORIES:
            if "错" in category or "字" in category:
                category = "错别字"
            elif "语" in category or "病" in category:
                category = "语病"
            else:
                category = "AI味/官话"

        severity = str(item.get("severity") or "medium").strip().lower()
        if severity not in _ALLOWED_SEVERITIES:
            severity = "high" if category == "错别字" else "medium"

        dedup_key = (category, original_text)
        if dedup_key in seen_originals:
            continue
        seen_originals.add(dedup_key)

        cleaned_issues.append(
            {
                "category": category,
                "severity": severity,
                "original_text": original_text,
                "advice": advice,
                "replacement_text": replacement_text,
                "suggestion": replacement_text or advice,
                "reason": reason or "建议优化此处表达，使其更准确自然。",
            }
        )

    return {
        "ai_flavor_score": score,
        "ai_flavor_comment": comment,
        "issues": cleaned_issues,
    }


async def _analyze_single_chunk(
    client: AsyncOpenAI,
    semaphore: asyncio.Semaphore,
    chunk_text: str,
) -> dict[str, Any]:
    """在并发信号量保护下异步调用 DeepSeek 检测单个文本块。"""
    async with semaphore:
        response = await client.chat.completions.create(
            model="deepseek-flash",
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": f"请质检以下文稿：\n\n{chunk_text}"},
            ],
            response_format={"type": "json_object"},
            extra_body={"thinking": {"type": "disabled"}},
            temperature=0.3,
        )

    content = response.choices[0].message.content or "{}"
    try:
        parsed = json.loads(content)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"AI 返回的结果不是合法 JSON：{exc}") from exc

    return _normalize_ai_result(parsed, chunk_text)


async def check_with_ai_async(text: str, mode: CheckMode = "quick") -> dict[str, Any]:
    """异步调用 DeepSeek 接口进行 AI 语义质检。

    - mode="quick"：长文档首/中/尾均匀抽样（最多 4 块）并发检测；
    - mode="full"：按约 2500 字切块，使用 asyncio 并发（并发上限 4）全量检测。
    """
    normalized_mode: CheckMode = "full" if mode == "full" else "quick"

    if not text or not text.strip():
        return {
            "ai_flavor_score": 0,
            "ai_flavor_comment": "未检测到可分析的正文内容。",
            "issues": [],
            "chunk_info": {
                "total_chunks": 0,
                "checked_chunks": 0,
                "check_mode": normalized_mode,
            },
        }

    client = _get_async_client()
    all_chunks = split_text_into_chunks(text, max_chars=CHUNK_MAX_CHARS)
    selected_chunks = select_chunks_for_mode(all_chunks, mode=normalized_mode)
    semaphore = asyncio.Semaphore(FULL_MAX_CONCURRENCY)

    try:
        if len(selected_chunks) == 1:
            res = await _analyze_single_chunk(client, semaphore, selected_chunks[0])
            res["chunk_info"] = {
                "total_chunks": len(all_chunks),
                "checked_chunks": 1,
                "check_mode": normalized_mode,
            }
            return res

        tasks = [
            _analyze_single_chunk(client, semaphore, chunk)
            for chunk in selected_chunks
        ]
        chunk_results = await asyncio.gather(*tasks)
    finally:
        await client.close()

    avg_score = int(
        round(
            sum(r["ai_flavor_score"] for r in chunk_results) / len(chunk_results)
        )
    )

    top_chunk = max(chunk_results, key=lambda r: r["ai_flavor_score"])
    base_comment = top_chunk["ai_flavor_comment"].rstrip("。")
    if normalized_mode == "quick" and len(all_chunks) > len(selected_chunks):
        note = f"（快速抽检：全文共 {len(all_chunks)} 块，已按首/中/尾均匀抽检 {len(selected_chunks)} 块）"
    else:
        mode_label = "全量检测" if normalized_mode == "full" else "快速抽检"
        note = f"（{mode_label}：已完成全部 {len(selected_chunks)} 块并发深度分析）"
    merged_comment = f"{base_comment}。{note}"

    merged_issues: list[dict[str, Any]] = []
    seen_keys: set[tuple[str, str]] = set()
    for res in chunk_results:
        for issue in res["issues"]:
            key = (issue["category"], issue["original_text"])
            if key in seen_keys:
                continue
            if issue["original_text"] not in text:
                continue
            seen_keys.add(key)
            merged_issues.append(issue)

    return {
        "ai_flavor_score": avg_score,
        "ai_flavor_comment": merged_comment,
        "issues": merged_issues,
        "chunk_info": {
            "total_chunks": len(all_chunks),
            "checked_chunks": len(selected_chunks),
            "check_mode": normalized_mode,
        },
    }


def check_with_ai(text: str, mode: CheckMode = "quick") -> dict[str, Any]:
    """同步兼容封装。"""
    return asyncio.run(check_with_ai_async(text, mode=mode))
