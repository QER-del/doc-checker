"""基于智谱 AI 多模态视觉模型 (glm-4v-flash) 的 Word 图文一致性与截图质量体检模块。

功能：
1. 从 .docx 文档中按顺序提取嵌入图片，使用 Pillow 压缩为 JPEG Base64（模型送检图 + 前端缩略图）；
2. 自动提取图片紧邻的前一段与后一段文字作为上下文；
3. 调用智谱 OpenAI 兼容接口（glm-4v-flash）审查：图文一致性、截图质量与规范图注建议；
4. 防限流与优雅降级：quick 模式最多抽检前 3 张，full 模式并发上限 2；未配置 Key 或单图异常时不中断主流程。
"""

from __future__ import annotations

import asyncio
import base64
import io
import json
import os
import re
from pathlib import Path
from typing import Any, Literal

import docx
from docx.oxml.ns import qn
from dotenv import load_dotenv
from openai import AsyncOpenAI
from PIL import Image

from docx_checker import iter_document_paragraphs

_ENV_PATH = Path(__file__).resolve().parent / ".env"
load_dotenv(dotenv_path=_ENV_PATH)

ZHIPU_BASE_URL = "https://open.bigmodel.cn/api/paas/v4/"
ZHIPU_VISION_MODEL = "glm-4v-flash"

QUICK_MAX_IMAGES = 3
VISION_MAX_CONCURRENCY = 2
MODEL_IMAGE_MAX_SIDE = 1280
THUMBNAIL_MAX_SIDE = 240

CheckMode = Literal["quick", "full"]

_R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
_R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_V_IMAGEDATA = "{urn:schemas-microsoft-com:vml}imagedata"


def _compress_image_to_base64(
    blob: bytes, max_side: int, quality: int
) -> str | None:
    """使用 Pillow 将二进制图片安全缩放并转为 JPEG Data URL。"""
    try:
        with Image.open(io.BytesIO(blob)) as img:
            # 将透明通道合成到白底，避免 PNG 透明区域转 JPEG 后变黑
            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                rgba = img.convert("RGBA")
                bg = Image.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[-1])
                rgb = bg
            else:
                rgb = img.convert("RGB")

            rgb.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
            out = io.BytesIO()
            rgb.save(out, format="JPEG", quality=quality, optimize=True)
            b64 = base64.b64encode(out.getvalue()).decode("ascii")
            return f"data:image/jpeg;base64,{b64}"
    except Exception:
        return None


def extract_docx_images_with_context(content: bytes) -> list[dict[str, Any]]:
    """按文档实际阅读顺序提取普通段落及所有表格单元格内的嵌入图片（自动去重合并单元格）及前后文上下文。"""
    document = docx.Document(io.BytesIO(content))
    all_entries = iter_document_paragraphs(document)
    para_texts = [entry["paragraph"].text.strip() for entry in all_entries]

    def _find_prev_text(pos: int) -> str:
        for i in range(pos - 1, -1, -1):
            if para_texts[i]:
                return para_texts[i][:300]
        return ""

    def _find_next_text(pos: int) -> str:
        for i in range(pos + 1, len(para_texts)):
            if para_texts[i]:
                return para_texts[i][:300]
        return ""

    extracted: list[dict[str, Any]] = []
    image_seq = 0
    seen_p_rids: set[tuple[int, str]] = set()

    for idx_zero, entry in enumerate(all_entries):
        para = entry["paragraph"]
        p_el = para._p
        p_id = id(p_el)
        r_ids: list[str] = []

        # 1. DrawingML 图片 (<a:blip r:embed="rIdX"/>)
        for blip in p_el.findall(f".//{qn('a:blip')}"):
            rid = blip.get(_R_EMBED)
            if rid:
                r_ids.append(rid)

        # 2. 旧版 VML 图片 (<v:imagedata r:id="rIdX"/>)
        for vimg in p_el.findall(f".//{_V_IMAGEDATA}"):
            rid = vimg.get(_R_ID)
            if rid and rid not in r_ids:
                r_ids.append(rid)

        if not r_ids:
            continue

        rel_parts = para.part.related_parts
        prev_text = _find_prev_text(idx_zero)
        next_text = _find_next_text(idx_zero)
        own_text = para_texts[idx_zero][:200]

        for rid in r_ids:
            # 同一段落内同一关系节点去重（避免某些 Word 兼容双写节点导致同一张图重复提取）
            if (p_id, rid) in seen_p_rids:
                continue
            seen_p_rids.add((p_id, rid))

            part = rel_parts.get(rid)
            if part is None:
                continue
            blob = getattr(part, "blob", None)
            if not blob:
                continue

            model_url = _compress_image_to_base64(
                blob, max_side=MODEL_IMAGE_MAX_SIDE, quality=80
            )
            thumb_url = _compress_image_to_base64(
                blob, max_side=THUMBNAIL_MAX_SIDE, quality=72
            )
            if not model_url or not thumb_url:
                continue

            image_seq += 1
            extracted.append(
                {
                    "image_index": image_seq,
                    "paragraph_index": idx_zero + 1,
                    "in_table": entry["in_table"],
                    "table_num": entry["table_num"],
                    "own_text": own_text,
                    "prev_text": prev_text,
                    "next_text": next_text,
                    "model_data_url": model_url,
                    "thumbnail_base64": thumb_url,
                }
            )

    return extracted


def parse_vision_json(raw_text: str) -> dict[str, Any]:
    """容错解析视觉模型返回的 JSON，自动剥离 ```json 代码块与多余前后缀。"""
    cleaned = (raw_text or "").strip()
    # 去掉 Markdown 代码块围栏
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    cleaned = cleaned.strip()

    try:
        parsed = json.loads(cleaned)
        if isinstance(parsed, dict):
            return parsed
    except json.JSONDecodeError:
        pass

    # 兜底提取最外层 {...}
    match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
    if match:
        try:
            parsed = json.loads(match.group(0))
            if isinstance(parsed, dict):
                return parsed
        except json.JSONDecodeError:
            pass

    # 最终降级：保留原始文字作为审查说明
    return {
        "has_issue": True,
        "severity": "info",
        "text_image_consistent": True,
        "quality_ok": True,
        "summary_reason": cleaned[:200] if cleaned else "模型返回了非标准格式响应。",
        "suggestion": "请人工复核该图片的清晰度与上下文匹配情况。",
        "caption_suggestion": "",
    }


def _build_vision_prompt(item: dict[str, Any]) -> str:
    prev_ctx = item["prev_text"] or "（无上文）"
    next_ctx = item["next_text"] or "（无下文）"
    own_ctx = f"\n同段文字：{item['own_text']}" if item["own_text"] else ""

    return f"""你是一位严谨的文档视觉编辑与排版质检专家。这是 Word 文档中的第 {item['image_index']} 张图片（位于第 {item['paragraph_index']} 段）。

图片紧邻的文档上下文如下：
- 前一段文字：{prev_ctx}
- 后一段文字：{next_ctx}{own_ctx}

请结合图片画面与上下文，重点审查以下三点，并严格只输出一个 JSON 对象（不要输出额外解释）：
{{
  "has_issue": true 或 false,
  "severity": "error" | "warning" | "info",
  "text_image_consistent": true 或 false,
  "consistency_note": "说明正文描述与图片画面是否吻合（30字以内）",
  "quality_ok": true 或 false,
  "quality_note": "说明截图是否清晰、有无裁切不全或桌面/任务栏/浏览器标签等杂物（30字以内）",
  "caption_suggestion": "为该图拟定一句简明规范的中文图注（例如：图 {item['image_index']} 某某界面示意图）",
  "summary_reason": "综合审查意见（结合图文一致性和截图质量给出清晰结论）",
  "advice": "具体可落地的视觉或图文改进思路（面向用户阅读）",
  "replacement_text": ""
}}

判定标准：
- 若图文明显不符、图片严重模糊/裁切关键信息，severity 设为 "error"，has_issue 为 true；
- 若截图带无关桌面/任务栏/多余边框，或后一段缺少规范图注，severity 设为 "warning"，has_issue 为 true；
- 若图文吻合、画面清晰规范，severity 设为 "info"，has_issue 为 false，但仍需给出简短正向评价和参考图注。"""


async def _inspect_single_image(
    client: AsyncOpenAI,
    semaphore: asyncio.Semaphore,
    item: dict[str, Any],
) -> dict[str, Any]:
    """在并发信号量保护下审查单张图片，异常时优雅降级。"""
    img_idx = item["image_index"]
    para_idx = item["paragraph_index"]
    snippet = f"[图片 {img_idx} · 第 {para_idx} 段]"

    try:
        async with semaphore:
            response = await client.chat.completions.create(
                model=ZHIPU_VISION_MODEL,
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {
                                "type": "image_url",
                                "image_url": {"url": item["model_data_url"]},
                            },
                            {
                                "type": "text",
                                "text": _build_vision_prompt(item),
                            },
                        ],
                    }
                ],
                temperature=0.2,
            )

        raw_content = response.choices[0].message.content or ""
        parsed = parse_vision_json(raw_content)

        severity = str(parsed.get("severity") or "info").lower()
        if severity not in ("error", "warning", "info"):
            severity = "warning" if parsed.get("has_issue") else "info"

        consistency_note = str(parsed.get("consistency_note") or "").strip()
        quality_note = str(parsed.get("quality_note") or "").strip()
        summary_reason = str(parsed.get("summary_reason") or "").strip()
        advice = str(parsed.get("advice") or parsed.get("suggestion") or "").strip()
        caption_suggestion = str(parsed.get("caption_suggestion") or "").strip()

        # 组装清晰的审查意见
        reason_parts = []
        if summary_reason:
            reason_parts.append(summary_reason)
        if consistency_note and consistency_note not in summary_reason:
            reason_parts.append(f"图文匹配：{consistency_note}")
        if quality_note and quality_note not in summary_reason:
            reason_parts.append(f"画面质量：{quality_note}")
        final_reason = "；".join(reason_parts) or "已完成多模态图文视觉审查。"

        if not advice:
            advice = (
                "画面与上下文匹配良好，建议保留并核对图注编号。"
                if severity == "info"
                else "建议根据审查意见重新截取清晰图片或补充说明文字。"
            )

        return {
            "paragraph_index": para_idx,
            "category": "vision",
            "severity": severity,
            "snippet": snippet,
            "reason": final_reason,
            "advice": advice,
            "replacement_text": "",
            "suggestion": advice,
            "thumbnail_base64": item["thumbnail_base64"],
            "caption_suggestion": caption_suggestion,
        }
    except Exception:
        # 单张图片调用失败优雅降级，不阻塞整体质检
        return {
            "paragraph_index": para_idx,
            "category": "vision",
            "severity": "info",
            "snippet": snippet,
            "reason": f"图片 {img_idx} 的多模态视觉审查因接口调用异常暂时跳过。",
            "suggestion": "请稍后重试，或人工核查该图片清晰度与图注。",
            "thumbnail_base64": item["thumbnail_base64"],
            "caption_suggestion": "",
        }


async def check_docx_vision_async(
    content: bytes, mode: CheckMode = "quick"
) -> list[dict[str, Any]]:
    """对 .docx 中的嵌入图片执行智谱 GLM-4V-Flash 图文一致性与质量体检。"""
    images = extract_docx_images_with_context(content)
    if not images:
        return []

    load_dotenv(dotenv_path=_ENV_PATH, override=False)
    api_key = os.getenv("ZHIPU_API_KEY", "").strip()
    if not api_key:
        # 未配置 ZHIPU_API_KEY 时优雅降级，返回一条提示信息而不崩溃
        return [
            {
                "paragraph_index": images[0]["paragraph_index"],
                "category": "vision",
                "severity": "info",
                "snippet": f"[共检测到 {len(images)} 张图片]",
                "reason": "未在 backend/.env 中检测到 ZHIPU_API_KEY，已跳过多模态图文体检。",
                "suggestion": "请在 backend/.env 中添加 ZHIPU_API_KEY=你的智谱API密钥 后重新勾选开启。",
                "thumbnail_base64": images[0]["thumbnail_base64"],
                "caption_suggestion": "",
            }
        ]

    selected_images = images[:QUICK_MAX_IMAGES] if mode == "quick" else images
    semaphore = asyncio.Semaphore(VISION_MAX_CONCURRENCY)
    client = AsyncOpenAI(api_key=api_key, base_url=ZHIPU_BASE_URL)

    try:
        tasks = [
            _inspect_single_image(client, semaphore, img_item)
            for img_item in selected_images
        ]
        results = list(await asyncio.gather(*tasks))
    finally:
        await client.close()

    # quick 模式下如果文档图片超过 3 张，附加一条说明提示
    if mode == "quick" and len(images) > QUICK_MAX_IMAGES:
        results.append(
            {
                "paragraph_index": images[QUICK_MAX_IMAGES]["paragraph_index"],
                "category": "vision",
                "severity": "info",
                "snippet": f"[快速抽检提示 · 共 {len(images)} 张图片]",
                "reason": f"当前为「快速抽检」模式，已抽检前 {QUICK_MAX_IMAGES} 张图片，其余 {len(images) - QUICK_MAX_IMAGES} 张未送检。",
                "suggestion": "如需审查文档中的全部图片，请切换为「全量检测」模式后重新质检。",
                "thumbnail_base64": "",
                "caption_suggestion": "",
            }
        )

    return results
