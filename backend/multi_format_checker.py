"""多格式文档深度质检模块（PDF / 图片 / Markdown）。

- PDF：基于 PyMuPDF (fitz) 统计总页数、字数、字体分布，检测空白页与单页字体混用，
  并将页面渲染为图片送给智谱 glm-4v-flash 进行版面美观度、图文一致性及错别字审查；
- 图片：使用 Pillow 生成预览图与缩略图，调用智谱 glm-4v-flash 审查画面文字错别字/语病、
  视觉排版对齐与留白层级、截图清晰度与杂物；
- Markdown：检测标题层级跳跃、未闭合代码块、空链接与空图片引用。
"""

from __future__ import annotations

import asyncio
import io
import os
import re
from collections import Counter
from pathlib import Path
from typing import Any, Literal

import pymupdf as fitz  # PyMuPDF
from dotenv import load_dotenv
from openai import AsyncOpenAI
from PIL import Image

from vision_service import (
    MODEL_IMAGE_MAX_SIDE,
    THUMBNAIL_MAX_SIDE,
    VISION_MAX_CONCURRENCY,
    ZHIPU_BASE_URL,
    ZHIPU_VISION_MODEL,
    _compress_image_to_base64,
    parse_vision_json,
)

_ENV_PATH = Path(__file__).resolve().parent / ".env"
load_dotenv(dotenv_path=_ENV_PATH)

CheckMode = Literal["quick", "full"]

PDF_QUICK_MAX_PAGES = 3
PDF_FULL_MAX_PAGES = 8
IMAGE_PREVIEW_MAX_SIDE = 960

_FONT_ALIAS_MAP = {
    "SimSun": "宋体",
    "NSimSun": "新宋体",
    "SimHei": "黑体",
    "KaiTi": "楷体",
    "FangSong": "仿宋",
    "MicrosoftYaHei": "微软雅黑",
    "Microsoft YaHei": "微软雅黑",
    "DengXian": "等线",
    "STSong": "华文宋体",
    "STHeiti": "华文黑体",
    "STKaiti": "华文楷体",
    "STFangsong": "华文仿宋",
    "PingFangSC": "苹方",
    "SourceHanSansCN": "思源黑体",
    "SourceHanSerifCN": "思源宋体",
}


def _clean_pdf_font_name(raw_name: str) -> str:
    """清理 PDF 子集字体前缀（如 ABCDEF+SimSun-Regular -> 宋体）。"""
    if not raw_name:
        return "未知字体"
    name = raw_name.split("+", 1)[-1].strip()
    # 去掉常见字重后缀用于归类
    base = re.sub(r"[-,](?:Bold|Italic|Regular|Medium|Light|Heavy|MT|PSMT)+$", "", name, flags=re.IGNORECASE)
    for k, v in _FONT_ALIAS_MAP.items():
        if base.lower() == k.lower() or base.lower().startswith(k.lower()):
            return v
    return base or name


def _get_zhipu_key() -> str:
    load_dotenv(dotenv_path=_ENV_PATH, override=False)
    return os.getenv("ZHIPU_API_KEY", "").strip()


# ==================== 1. PDF 深度解析与视觉体检 ====================


async def _inspect_pdf_page_vision(
    client: AsyncOpenAI,
    semaphore: asyncio.Semaphore,
    page_num: int,
    model_data_url: str,
    thumbnail_base64: str,
    page_text: str,
) -> dict[str, Any]:
    """调用智谱 glm-4v-flash 对单页 PDF 渲染图进行版面美观度、图文一致性及错别字审查。"""
    snippet = f"[第 {page_num} 页版面视觉]"
    text_preview = (page_text.strip()[:400] or "（该页未提取到可选中文字，可能为扫描图或纯图页）")
    prompt = f"""你是一位资深的文档排版与视觉审稿专家。这是 PDF 文档的第 {page_num} 页页面截图。

该页提取到的文本参考（如为扫描件则为空）：
{text_preview}

请结合整页视觉画面，重点审查以下三点，并严格只输出一个 JSON 对象（不要输出额外解释）：
{{
  "has_issue": true 或 false,
  "severity": "error" | "warning" | "info",
  "summary_reason": "综合评价该页版面美观度、对齐留白、图文一致性及画面中肉眼可见的错别字/乱码问题",
  "suggestion": "具体可落地的排版或文字修改建议",
  "caption_suggestion": "如果该页包含缺图注的图表，给出一句规范图注，否则留空字符串"
}}

判定标准：
- 若页面存在明显文字错别字/乱码、文字遮挡截断、图文严重不符或扫描模糊难辨，severity 设为 "error"；
- 若版面拥挤、留白失衡、对齐凌乱、字号层级混乱或图表缺图注，severity 设为 "warning"；
- 若版面整洁清晰、图文规范，severity 设为 "info"。"""

    try:
        async with semaphore:
            response = await client.chat.completions.create(
                model=ZHIPU_VISION_MODEL,
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {"type": "image_url", "image_url": {"url": model_data_url}},
                            {"type": "text", "text": prompt},
                        ],
                    }
                ],
                temperature=0.2,
            )
        parsed = parse_vision_json(response.choices[0].message.content or "")
        severity = str(parsed.get("severity") or "info").lower()
        if severity not in ("error", "warning", "info"):
            severity = "warning" if parsed.get("has_issue") else "info"

        return {
            "paragraph_index": page_num,
            "location_label": f"第 {page_num} 页",
            "category": "vision",
            "severity": severity,
            "snippet": snippet,
            "reason": str(parsed.get("summary_reason") or "已完成该页多模态视觉审查。").strip(),
            "suggestion": str(parsed.get("suggestion") or "版面整体规范，建议保持当前视觉风格。").strip(),
            "thumbnail_base64": thumbnail_base64,
            "caption_suggestion": str(parsed.get("caption_suggestion") or "").strip(),
        }
    except Exception as exc:
        return {
            "paragraph_index": page_num,
            "location_label": f"第 {page_num} 页",
            "category": "vision",
            "severity": "info",
            "snippet": snippet,
            "reason": f"第 {page_num} 页多模态视觉审查暂时跳过（接口调用异常：{exc}）。",
            "suggestion": "请稍后重试或人工核查该页版面。",
            "thumbnail_base64": thumbnail_base64,
            "caption_suggestion": "",
        }


async def check_pdf_document_async(
    content: bytes,
    mode: CheckMode = "quick",
    enable_vision: bool = True,
) -> dict[str, Any]:
    """深度解析 PDF：统计页数/字数/字体分布、检查空白页与字体混用，并可选执行 GLM-4V 逐页视觉审查。"""
    doc = fitz.open(stream=content, filetype="pdf")
    try:
        total_pages = len(doc)
        total_chars = 0
        total_images = 0
        all_font_chars: Counter[str] = Counter()
        all_size_chars: Counter[float] = Counter()

        page_records: list[dict[str, Any]] = []
        page_texts: list[tuple[int, str]] = []

        for page_idx in range(total_pages):
            page_num = page_idx + 1
            page = doc[page_idx]
            raw_text = page.get_text("text") or ""
            stripped = raw_text.strip()
            page_texts.append((page_num, raw_text))

            visible_len = len(re.sub(r"\s+", "", raw_text))
            total_chars += visible_len

            img_count = len(page.get_images(full=True))
            total_images += img_count

            page_fonts: Counter[str] = Counter()
            text_dict = page.get_text("dict")
            for block in text_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        span_visible = re.sub(r"\s+", "", span.get("text") or "")
                        if not span_visible:
                            continue
                        f_name = _clean_pdf_font_name(span.get("font") or "")
                        s_len = len(span_visible)
                        all_font_chars[f_name] += s_len
                        page_fonts[f_name] += s_len
                        size_pt = round(float(span.get("size") or 0), 1)
                        if size_pt > 0:
                            all_size_chars[size_pt] += s_len

            page_records.append(
                {
                    "page_num": page_num,
                    "text": raw_text,
                    "stripped": stripped,
                    "visible_len": visible_len,
                    "img_count": img_count,
                    "fonts": page_fonts,
                }
            )

        # 统计全文档字体占比
        total_font_chars = sum(all_font_chars.values())
        font_stats: list[dict[str, Any]] = []
        if total_font_chars > 0:
            for font_name, count in all_font_chars.most_common():
                font_stats.append(
                    {
                        "font": font_name,
                        "char_count": count,
                        "percentage": round(count * 100.0 / total_font_chars, 1),
                    }
                )

        main_font = font_stats[0]["font"] if font_stats else "未知字体"
        main_size = all_size_chars.most_common(1)[0][0] if all_size_chars else None

        # 生成版面与字体规范问题（归入 Word排版 / 版面规范）
        format_issues: list[dict[str, Any]] = []
        for rec in page_records:
            p_num = rec["page_num"]
            preview = re.sub(r"\s+", " ", rec["stripped"])[:30]
            if len(rec["stripped"]) > 30:
                preview += "…"

            # 1) 空白页检测
            if rec["visible_len"] == 0 and rec["img_count"] == 0:
                format_issues.append(
                    {
                        "paragraph_index": p_num,
                        "location_label": f"第 {p_num} 页",
                        "category": "spacing",
                        "severity": "warning",
                        "snippet": f"[第 {p_num} 页 空白页]",
                        "reason": f"第 {p_num} 页未检测到任何文字或图片，疑似多余空白页。",
                        "suggestion": "如非章节双面打印刻意留白，建议删除该空白页以保持文档紧凑。",
                    }
                )
                continue

            # 2) 单页字体混用检测
            page_fonts = rec["fonts"]
            if page_fonts and len(page_fonts) >= 3:
                top_fonts = "、".join(f for f, _ in page_fonts.most_common(4))
                format_issues.append(
                    {
                        "paragraph_index": p_num,
                        "location_label": f"第 {p_num} 页",
                        "category": "font",
                        "severity": "warning",
                        "snippet": f"[第 {p_num} 页] {preview or '页面文字'}",
                        "reason": f"第 {p_num} 页同时混用了 {len(page_fonts)} 种字体（{top_fonts}），版面字体不够统一。",
                        "suggestion": f"建议在源文档中将该页正文统一为全文档主流字体「{main_font}」。",
                    }
                )
            elif page_fonts and main_font != "未知字体":
                # 若整页正文主要字体偏离主流字体（且该页字数 >= 30）
                page_top_font, page_top_cnt = page_fonts.most_common(1)[0]
                if page_top_font != main_font and rec["visible_len"] >= 30 and page_top_cnt / rec["visible_len"] >= 0.6:
                    format_issues.append(
                        {
                            "paragraph_index": p_num,
                            "location_label": f"第 {p_num} 页",
                            "category": "font",
                            "severity": "info",
                            "snippet": f"[第 {p_num} 页] {preview or '页面文字'}",
                            "reason": f"第 {p_num} 页主要使用「{page_top_font}」，与全文档主流字体「{main_font}」不一致。",
                            "suggestion": f"如非封面或附录特殊要求，建议统一为「{main_font}」。",
                        }
                    )

        # 3) PDF 页面渲染与多模态 GLM-4V 视觉审查
        vision_issues: list[dict[str, Any]] = []
        if enable_vision and total_pages > 0:
            max_vision_pages = PDF_QUICK_MAX_PAGES if mode == "quick" else PDF_FULL_MAX_PAGES
            target_page_indices = list(range(min(total_pages, max_vision_pages)))

            rendered_pages: list[tuple[int, str, str, str]] = []
            for p_idx in target_page_indices:
                page = doc[p_idx]
                pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
                jpg_bytes = pix.tobytes("jpeg")
                model_url = _compress_image_to_base64(jpg_bytes, MODEL_IMAGE_MAX_SIDE, 80)
                thumb_url = _compress_image_to_base64(jpg_bytes, THUMBNAIL_MAX_SIDE, 72)
                if model_url and thumb_url:
                    rendered_pages.append((p_idx + 1, model_url, thumb_url, page_records[p_idx]["text"]))

            api_key = _get_zhipu_key()
            if not api_key:
                vision_issues.append(
                    {
                        "paragraph_index": 1,
                        "location_label": "第 1 页",
                        "category": "vision",
                        "severity": "info",
                        "snippet": f"[PDF 视觉审查 · 共 {total_pages} 页]",
                        "reason": "未在 backend/.env 中检测到 ZHIPU_API_KEY，已跳过 PDF 页面视觉审查。",
                        "suggestion": "请在 backend/.env 中配置 ZHIPU_API_KEY 后重新上传体验 GLM-4V 页面体检。",
                        "thumbnail_base64": rendered_pages[0][2] if rendered_pages else "",
                        "caption_suggestion": "",
                    }
                )
            elif rendered_pages:
                semaphore = asyncio.Semaphore(VISION_MAX_CONCURRENCY)
                client = AsyncOpenAI(api_key=api_key, base_url=ZHIPU_BASE_URL)
                try:
                    tasks = [
                        _inspect_pdf_page_vision(client, semaphore, p_num, m_url, t_url, p_txt)
                        for p_num, m_url, t_url, p_txt in rendered_pages
                    ]
                    vision_issues = list(await asyncio.gather(*tasks))
                finally:
                    await client.close()

                if total_pages > len(rendered_pages):
                    mode_name = "快速抽检" if mode == "quick" else "全量检测"
                    vision_issues.append(
                        {
                            "paragraph_index": len(rendered_pages) + 1,
                            "location_label": f"第 {len(rendered_pages) + 1}–{total_pages} 页",
                            "category": "vision",
                            "severity": "info",
                            "snippet": f"[视觉抽检范围说明 · 共 {total_pages} 页]",
                            "reason": f"当前「{mode_name}」模式已视觉审查前 {len(rendered_pages)} 页，其余 {total_pages - len(rendered_pages)} 页仅做了文字与字体统计。",
                            "suggestion": "快速模式默认抽检前 3 页，切换「全量检测」最多可并发视觉审查前 8 页。",
                            "thumbnail_base64": "",
                            "caption_suggestion": "",
                        }
                    )

        doc_stats = {
            "doc_type": "pdf",
            "total_pages": total_pages,
            "total_paragraphs": total_pages,
            "total_chars": total_chars,
            "table_count": 0,
            "image_count": total_images,
            "main_font": main_font,
            "main_font_size_pt": main_size,
            "font_stats": font_stats,
        }

        full_text = "\n\n".join(t.strip() for _, t in page_texts if t.strip())
        return {
            "doc_stats": doc_stats,
            "format_issues": format_issues,
            "vision_issues": vision_issues,
            "page_texts": page_texts,
            "full_text": full_text,
        }
    finally:
        doc.close()


# ==================== 2. 图片多模态视觉体检 ====================


async def check_image_document_async(content: bytes, filename: str) -> dict[str, Any]:
    """对上传的图片（PNG/JPG/JPEG/WEBP）执行 Pillow 压缩与智谱 GLM-4V-Flash 视觉排版/错别字审查。"""
    try:
        with Image.open(io.BytesIO(content)) as img:
            width, height = img.size
            img_format = (img.format or Path(filename).suffix.lstrip(".") or "IMAGE").upper()
    except Exception as exc:
        raise ValueError(f"无法读取图片「{filename}」，请确认文件未损坏：{exc}") from exc

    model_url = _compress_image_to_base64(content, MODEL_IMAGE_MAX_SIDE, 85)
    preview_url = _compress_image_to_base64(content, IMAGE_PREVIEW_MAX_SIDE, 82)
    thumb_url = _compress_image_to_base64(content, THUMBNAIL_MAX_SIDE, 75)
    if not model_url or not preview_url or not thumb_url:
        raise ValueError(f"图片「{filename}」格式不受支持或无法转换。")

    doc_stats: dict[str, Any] = {
        "doc_type": "image",
        "total_paragraphs": 0,
        "total_chars": 0,
        "table_count": 0,
        "image_count": 1,
        "image_width": width,
        "image_height": height,
        "image_format": img_format,
        "preview_base64": preview_url,
        "main_font": f"{width} × {height} px ({img_format})",
        "main_font_size_pt": None,
        "font_stats": [],
    }

    api_key = _get_zhipu_key()
    if not api_key:
        return {
            "doc_stats": doc_stats,
            "visual_score": 0,
            "overall_comment": "未检测到 ZHIPU_API_KEY，已跳过图片多模态审查。",
            "extracted_text": "",
            "vision_issues": [
                {
                    "paragraph_index": None,
                    "location_label": "整图审查",
                    "category": "vision",
                    "severity": "info",
                    "snippet": f"[图片 {width}×{height}]",
                    "reason": "未在 backend/.env 中检测到 ZHIPU_API_KEY，无法调用智谱 GLM-4V 进行图片体检。",
                    "suggestion": "请在 backend/.env 中配置 ZHIPU_API_KEY=你的智谱API密钥 后重试。",
                    "thumbnail_base64": thumb_url,
                    "caption_suggestion": "",
                }
            ],
        }

    prompt = """你是一位资深的视觉设计师、公众号排版编辑与文字校对专家。请对这张图片（可能是公众号长图、秀米排版、海报、PPT 或软件文档截图）进行全面多模态体检。

请重点审查以下三方面，并严格只输出一个 JSON 对象（不要输出额外解释）：
{
  "visual_score": 0到100之间的整数（100表示画面极度清晰美观无错字，0表示问题严重）,
  "overall_comment": "一句话犀利、实用的综合视觉与文字点评（不超过60字）",
  "extracted_text": "简要提取画面中最核心的标题或文字内容（不超过200字，若无文字留空）",
  "issues": [
    {
      "aspect": "文字错别字/语病" | "视觉排版与层级" | "截图清晰度与杂物",
      "severity": "error" | "warning" | "info",
      "reason": "具体指出发现的问题所在（如具体错别字、对齐歪斜、留白过挤、字号层级不明、含任务栏/水印/裁切不全等）",
      "suggestion": "可落地的具体修改建议",
      "caption_suggestion": "如适用，给出规范图注建议，否则留空"
    }
  ]
}

要求：
1. 若画面中有错别字、病句或标点明显错误，务必在 issues 中逐条指出（severity="error"）；
2. 若存在排版拥挤、对齐失衡、对比度不足或截屏带入无关桌面/浏览器栏，务必指出（severity="warning"）；
3. 若整体非常优秀没有明显缺陷，也请给出 1 条 severity="info" 的正向肯定与优化参考。"""

    client = AsyncOpenAI(api_key=api_key, base_url=ZHIPU_BASE_URL)
    try:
        response = await client.chat.completions.create(
            model=ZHIPU_VISION_MODEL,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "image_url", "image_url": {"url": model_url}},
                        {"type": "text", "text": prompt},
                    ],
                }
            ],
            temperature=0.2,
        )
        parsed = parse_vision_json(response.choices[0].message.content or "")
    except Exception as exc:
        return {
            "doc_stats": doc_stats,
            "visual_score": 0,
            "overall_comment": f"智谱视觉接口调用失败：{exc}",
            "extracted_text": "",
            "vision_issues": [
                {
                    "paragraph_index": None,
                    "location_label": "整图审查",
                    "category": "vision",
                    "severity": "warning",
                    "snippet": f"[图片 {width}×{height}]",
                    "reason": f"调用 GLM-4V-Flash 审查图片失败：{exc}",
                    "suggestion": "请检查网络连接或 ZHIPU_API_KEY 额度后重试。",
                    "thumbnail_base64": thumb_url,
                    "caption_suggestion": "",
                }
            ],
        }
    finally:
        await client.close()

    try:
        visual_score = max(0, min(100, int(round(float(parsed.get("visual_score", 80))))))
    except (TypeError, ValueError):
        visual_score = 80

    overall_comment = str(parsed.get("overall_comment") or "已完成多模态视觉与文字体检。").strip()
    extracted_text = str(parsed.get("extracted_text") or "").strip()
    doc_stats["total_chars"] = len(re.sub(r"\s+", "", extracted_text))

    vision_issues: list[dict[str, Any]] = []
    raw_issues = parsed.get("issues")
    if isinstance(raw_issues, list) and raw_issues:
        for item in raw_issues:
            if not isinstance(item, dict):
                continue
            sev = str(item.get("severity") or "warning").lower()
            if sev not in ("error", "warning", "info"):
                sev = "warning"
            aspect = str(item.get("aspect") or "视觉体检").strip()
            vision_issues.append(
                {
                    "paragraph_index": None,
                    "location_label": aspect,
                    "category": "vision",
                    "severity": sev,
                    "snippet": f"[{aspect} · {width}×{height}]",
                    "reason": str(item.get("reason") or overall_comment).strip(),
                    "suggestion": str(item.get("suggestion") or "建议结合视觉层级与清晰度微调。").strip(),
                    "thumbnail_base64": thumb_url,
                    "caption_suggestion": str(item.get("caption_suggestion") or "").strip(),
                }
            )
    else:
        vision_issues.append(
            {
                "paragraph_index": None,
                "location_label": "整图审查",
                "category": "vision",
                "severity": "info",
                "snippet": f"[图片 {width}×{height}]",
                "reason": overall_comment,
                "suggestion": "画面整体清晰规范，可直接发布使用。",
                "thumbnail_base64": thumb_url,
                "caption_suggestion": "",
            }
        )

    return {
        "doc_stats": doc_stats,
        "visual_score": visual_score,
        "overall_comment": overall_comment,
        "extracted_text": extracted_text,
        "vision_issues": vision_issues,
    }


# ==================== 3. Markdown 语法与排版规范检查 ====================

_MD_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+)$")
_MD_EMPTY_LINK_RE = re.compile(r"(!?\[[^\]]*\]\(\s*\)|!?\[\s*\]\([^)]*\))")


def check_markdown_document(text: str) -> dict[str, Any]:
    """解析 Markdown 文档，检测标题层级跳跃、未闭合代码块、空链接与空图片引用。"""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized.split("\n")

    format_issues: list[dict[str, Any]] = []
    in_code_block = False
    code_block_start_line: int | None = None
    code_block_count = 0
    heading_count = 0
    image_ref_count = 0
    prev_heading_level: int | None = None

    for line_num, line in enumerate(lines, start=1):
        stripped = line.strip()

        # 1) 代码块开闭检测（```）
        if stripped.startswith("```"):
            if not in_code_block:
                in_code_block = True
                code_block_start_line = line_num
                code_block_count += 1
            else:
                in_code_block = False
                code_block_start_line = None
            continue

        if in_code_block:
            continue

        # 统计 Markdown 图片引用数
        image_ref_count += len(re.findall(r"!\[[^\]]*\]\([^)]*\)", line))

        # 2) 标题层级跳跃检测（如 # 直接跳到 ###）
        h_match = _MD_HEADING_RE.match(stripped)
        if h_match:
            heading_count += 1
            level = len(h_match.group(1))
            title_text = h_match.group(2).strip()
            if prev_heading_level is not None and level > prev_heading_level + 1:
                expected_hashes = "#" * (prev_heading_level + 1)
                format_issues.append(
                    {
                        "paragraph_index": line_num,
                        "location_label": f"第 {line_num} 行",
                        "category": "md_heading",
                        "severity": "warning",
                        "snippet": stripped[:30] + ("…" if len(stripped) > 30 else ""),
                        "original_text": stripped,
                        "reason": f"第 {line_num} 行标题从 H{prev_heading_level} 直接跳级到 H{level}（「{title_text[:16]}」），破坏了文档大纲层级。",
                        "suggestion": f"{expected_hashes} {title_text}",
                    }
                )
            prev_heading_level = level

        # 3) 空链接或空图片引用检测 ([]() / ![]() / [文字]() / ![](url))
        for m in _MD_EMPTY_LINK_RE.finditer(line):
            bad_ref = m.group(0)
            is_img = bad_ref.startswith("!")
            kind_name = "空图片引用" if is_img else "空链接"
            format_issues.append(
                {
                    "paragraph_index": line_num,
                    "location_label": f"第 {line_num} 行",
                    "category": "md_link",
                    "severity": "warning",
                    "snippet": stripped[:30] + ("…" if len(stripped) > 30 else ""),
                    "original_text": bad_ref,
                    "reason": f"第 {line_num} 行存在{kind_name}「{bad_ref}」，渲染后链接或图片将无法正常显示。",
                    "suggestion": "请补充完整的 URL/图片描述，或删除该无效占位语法。",
                }
            )

    # 文件结束时检查是否存在未闭合代码块
    if in_code_block and code_block_start_line is not None:
        format_issues.append(
            {
                "paragraph_index": code_block_start_line,
                "location_label": f"第 {code_block_start_line} 行",
                "category": "md_codeblock",
                "severity": "error",
                "snippet": f"[第 {code_block_start_line} 行未闭合代码块 ```]",
                "original_text": "",
                "reason": f"第 {code_block_start_line} 行开启的代码块（```）直到文末仍未闭合，会导致后续全文渲染错乱。",
                "suggestion": "请在对应代码段末尾单独一行补全闭合标记 ```。",
            }
        )

    visible_chars = len(re.sub(r"\s+", "", normalized))
    doc_stats = {
        "doc_type": "md",
        "total_paragraphs": len(lines),
        "total_chars": visible_chars,
        "table_count": code_block_count,
        "image_count": image_ref_count,
        "heading_count": heading_count,
        "code_block_count": code_block_count,
        "main_font": "Markdown 文档",
        "main_font_size_pt": None,
        "font_stats": [],
    }

    return {
        "doc_stats": doc_stats,
        "format_issues": format_issues,
        "text": normalized,
    }
