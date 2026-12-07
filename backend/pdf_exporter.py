"""PDF 像素级样式继承原位无损修改、原生批注导出与净版 PDF 生成模块（基于 PyMuPDF）。

- 严格加载 backend/fonts/msyh_regular.ttc（常规）与 backend/fonts/msyh_bold.ttc（粗体），
  严禁使用 china-s；导出前调用 doc.subset_fonts() 子集化嵌入，跨平台无乱码且体积小巧；
- export_in_place_pdf：
  1. 擦除前通过 page.get_text("dict") 精确提取原文字的字号 size、RGB 颜色、起始 x0、
     精确基线 origin[1]、行高 line_height、段落右边界 max_x 及前缀加粗特征；
  2. 按 [x0 - 0.2, origin_y - size * 0.85, x1 + 0.5, origin_y + size * 0.25] 精确收紧遮罩，
     并传入 images=PDF_REDACT_IMAGE_NONE 与 graphics=PDF_REDACT_LINE_ART_NONE 保护头像、蓝条与圆点；
  3. 严禁使用会自动缩放字号的 insert_textbox，改用 fitz.TextWriter 从精确基线逐字绘制，
     自动继承冒号前缀加粗（如「团队验证：」「岗位匹配：」）与原始深灰字色。
"""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path
from typing import Any

import pymupdf as fitz

COMMENT_AUTHOR = "AI质检助手"
DEFAULT_MAX_PDF_ANNOTS = 200
_FONTS_DIR = Path(__file__).resolve().parent / "fonts"
_COLON_PREFIX_RE = re.compile(r"^([^：:\n]{1,12}[：:])(.*)$", re.DOTALL)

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

_GROUP_COLORS = {
    "错别字与语病": (0.98, 0.72, 0.75),
    "AI味与套话": (0.85, 0.78, 0.99),
    "标点规范": (1.0, 0.88, 0.55),
    "图文视觉": (0.72, 0.88, 1.0),
    "Word排版": (0.78, 0.82, 0.99),
}

_SUB_CATEGORY_LABELS = {
    "font": "字体字号",
    "indent": "空格缩进",
    "spacing": "空白页/行距",
    "image": "图片图注",
    "table": "表格规范",
    "vision": "图文视觉",
}


def get_msyh_font_paths() -> tuple[Path, Path]:
    """返回 (常规体路径, 粗体路径)，优先使用 backend/fonts/msyh_regular.ttc 与 msyh_bold.ttc。"""
    regular_path = _FONTS_DIR / "msyh_regular.ttc"
    bold_path = _FONTS_DIR / "msyh_bold.ttc"

    if not regular_path.is_file():
        for fallback in ("chinese_font.ttf", "chinese_font.ttc", "chinese_font.otf"):
            cand = _FONTS_DIR / fallback
            if cand.is_file():
                regular_path = cand
                break
    if not regular_path.is_file():
        raise FileNotFoundError(
            f"未在 {_FONTS_DIR} 找到常规中文字体 msyh_regular.ttc，请检查字体目录。"
        )

    if not bold_path.is_file():
        bold_path = regular_path

    return regular_path, bold_path


def load_msyh_fonts() -> tuple[fitz.Font, fitz.Font]:
    """加载微软雅黑常规体与粗体两个 fitz.Font 对象。"""
    regular_path, bold_path = get_msyh_font_paths()
    return fitz.Font(fontfile=str(regular_path)), fitz.Font(fontfile=str(bold_path))


def _int_color_to_rgb(color_int: Any) -> tuple[float, float, float]:
    """将 PyMuPDF span 的 24-bit 整型颜色值转换为 (r, g, b) 浮点元组。"""
    try:
        c = int(color_int)
        return (
            ((c >> 16) & 255) / 255.0,
            ((c >> 8) & 255) / 255.0,
            (c & 255) / 255.0,
        )
    except (TypeError, ValueError):
        return (0.2, 0.2, 0.2)


def _is_span_bold(span: dict[str, Any]) -> bool:
    flags = int(span.get("flags") or 0)
    if flags & 16:  # PDF font flag bit 4 = bold
        return True
    font_name = str(span.get("font") or "").lower()
    # 注意：不能匹配 "hei"（会误匹配 Microsoft YaHei 常规体）
    return any(tok in font_name for tok in ("bold", "semibold", "demibold", "heavy", "black", "msyhbd", "simhei"))


def _rect_vertical_overlap_ratio(r1: fitz.Rect, r2: fitz.Rect) -> float:
    inter = r1 & r2
    if inter.is_empty or inter.width <= 0 or inter.height <= 0:
        return 0.0
    min_h = min(r1.height, r2.height)
    if min_h <= 0:
        return 0.0
    return inter.height / min_h


def _extract_exact_typography(
    page: fitz.Page,
    search_rects: list[fitz.Rect],
    original_text: str,
) -> dict[str, Any]:
    """擦除前遍历 page.get_text("dict") 提取命中区域的精确排版参数。"""
    text_dict = page.get_text("dict")
    matched_spans: list[dict[str, Any]] = []
    block_max_x: float = max(r.x1 for r in search_rects)

    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        b_rect = fitz.Rect(block["bbox"])
        if not any(_rect_vertical_overlap_ratio(b_rect, sr) > 0.2 for sr in search_rects):
            continue

        block_hit = False
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                if not str(span.get("text") or "").strip():
                    continue
                s_rect = fitz.Rect(span["bbox"])
                # 仅收集与目标搜索矩形有明显重叠的 span，避免混入上下行或左侧圆点
                for sr in search_rects:
                    inter = s_rect & sr
                    if not inter.is_empty and inter.width > 0.5 and _rect_vertical_overlap_ratio(s_rect, sr) > 0.35:
                        matched_spans.append(span)
                        block_hit = True
                        break
        if block_hit:
            # 保留原段落块右边界作为最大折行边界（但不超出页面右边距）
            block_max_x = max(block_max_x, min(b_rect.x1, page.rect.width - 28.0))

    # 按基线纵坐标、横坐标排序
    matched_spans.sort(key=lambda sp: (round(float(sp["origin"][1]), 1), float(sp["bbox"][0])))

    first_sr = search_rects[0]
    if matched_spans:
        # 统计正文主导字号与颜色（跳过单独极短的前缀粗体 span，优先以主体文字为准）
        body_candidates = [sp for sp in matched_spans if not _is_span_bold(sp)] or matched_spans
        dominant_span = max(body_candidates, key=lambda sp: len(str(sp.get("text") or "")))
        size = float(dominant_span["size"])
        body_color = _int_color_to_rgb(dominant_span.get("color", 0))

        first_span = matched_spans[0]
        first_is_bold = _is_span_bold(first_span)
        prefix_color = _int_color_to_rgb(first_span.get("color", 0))

        # 精确第一行起始横坐标：严格从首个匹配字符的 x0 开始，绝不向左越界碰到圆点 ·
        first_x0 = float(first_sr.x0)
        first_origin_y = float(first_span["origin"][1])

        # 为每个 search_rect 匹配其所在行的精确基线 origin_y
        line_origins: list[float] = []
        for sr in search_rects:
            sr_mid_y = (sr.y0 + sr.y1) / 2.0
            best_sp = min(
                matched_spans,
                key=lambda sp: abs(((sp["bbox"][1] + sp["bbox"][3]) / 2.0) - sr_mid_y),
            )
            line_origins.append(float(best_sp["origin"][1]))

        # 计算精确行高（多行取相邻两行基线差值，单行默认 size * 1.38）
        distinct_ys: list[float] = []
        for y in sorted(line_origins):
            if not distinct_ys or abs(y - distinct_ys[-1]) > size * 0.4:
                distinct_ys.append(y)

        if len(distinct_ys) >= 2:
            diffs = [
                distinct_ys[i + 1] - distinct_ys[i]
                for i in range(len(distinct_ys) - 1)
                if distinct_ys[i + 1] - distinct_ys[i] > size * 0.8
            ]
            line_height = min(diffs) if diffs else size * 1.38
        else:
            line_height = size * 1.38

        all_bold = all(_is_span_bold(sp) for sp in matched_spans)
    else:
        # 极端兜底（正常可选中 PDF 都会命中 matched_spans）
        size = max(8.0, float(first_sr.height) * 0.78)
        body_color = (0.2, 0.2, 0.2)
        prefix_color = body_color
        first_is_bold = False
        all_bold = False
        first_x0 = float(first_sr.x0)
        first_origin_y = float(first_sr.y1 - size * 0.2)
        line_origins = [float(r.y1 - size * 0.2) for r in search_rects]
        line_height = size * 1.38

    has_colon_prefix = bool(_COLON_PREFIX_RE.match(original_text.strip()))

    # 折行起点：若为多行，后续折行左边界取各行最小 x0（通常是段落缩进起点）
    wrap_start_x = min(float(r.x0) for r in search_rects)

    # 寻找同高度右侧最近的文本块（例如简历右侧时间栏），避免折行撞到右侧栏；
    # 若右侧无遮挡，则允许延展至页面右侧安全边距，防止单行仅多 2 个字就产生孤字折行
    right_obstacle_x = page.rect.width - 36.0
    union_sr = fitz.Rect(search_rects[0])
    for sr in search_rects[1:]:
        union_sr |= sr
    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        b_rect = fitz.Rect(block["bbox"])
        if b_rect.x0 > union_sr.x1 + 8.0 and _rect_vertical_overlap_ratio(b_rect, union_sr) > 0.25:
            right_obstacle_x = min(right_obstacle_x, b_rect.x0 - 8.0)

    # 若是多行段落，优先遵循原段落块右边界；若为单行，可利用右侧可用空白至 right_obstacle_x
    effective_max_x = block_max_x if len(search_rects) >= 2 else max(block_max_x, right_obstacle_x)
    effective_max_x = min(effective_max_x, right_obstacle_x)

    return {
        "size": size,
        "body_color": body_color,
        "prefix_color": prefix_color,
        "first_x0": first_x0,
        "wrap_start_x": wrap_start_x,
        "first_origin_y": first_origin_y,
        "line_origins": line_origins,
        "line_height": line_height,
        "max_x": max(effective_max_x, first_x0 + size * 6),
        "first_is_bold": first_is_bold,
        "all_bold": all_bold,
        "has_colon_prefix": has_colon_prefix,
    }


def _sample_background_color(
    page: fitz.Page, redact_rect: fitz.Rect
) -> tuple[float, float, float]:
    """采样目标遮罩矩形外缘像素的背景色，带底纹/色块时自适应填色，白底则填纯白。"""
    try:
        pad = 2.0
        clip = fitz.Rect(
            max(0.0, redact_rect.x0 - pad),
            max(0.0, redact_rect.y0 - pad),
            min(page.rect.width, redact_rect.x1 + pad),
            min(page.rect.height, redact_rect.y1 + pad),
        )
        if clip.width <= 1 or clip.height <= 1:
            return (1.0, 1.0, 1.0)

        pix = page.get_pixmap(clip=clip, dpi=72, alpha=False)
        w, h = pix.width, pix.height
        if w < 2 or h < 2:
            return (1.0, 1.0, 1.0)

        samples = pix.samples
        # 采集四周边缘像素（避开中间文字笔画）
        border_colors: list[tuple[int, int, int]] = []
        for x in range(w):
            for y in (0, h - 1):
                idx = (y * w + x) * 3
                border_colors.append((samples[idx], samples[idx + 1], samples[idx + 2]))
        for y in range(1, h - 1):
            for x in (0, w - 1):
                idx = (y * w + x) * 3
                border_colors.append((samples[idx], samples[idx + 1], samples[idx + 2]))

        if not border_colors:
            return (1.0, 1.0, 1.0)

        # 量化到 4 级色阶取众数，稳定识别纯色底纹或浅灰背景
        quantized = Counter((r // 4 * 4, g // 4 * 4, b // 4 * 4) for r, g, b in border_colors)
        top_q = quantized.most_common(1)[0][0]
        matching = [
            c for c in border_colors
            if (c[0] // 4 * 4, c[1] // 4 * 4, c[2] // 4 * 4) == top_q
        ]
        avg_r = sum(c[0] for c in matching) / len(matching) / 255.0
        avg_g = sum(c[1] for c in matching) / len(matching) / 255.0
        avg_b = sum(c[2] for c in matching) / len(matching) / 255.0

        # 接近纯白直接归一化为 (1, 1, 1)
        if min(avg_r, avg_g, avg_b) > 0.96:
            return (1.0, 1.0, 1.0)
        return (avg_r, avg_g, avg_b)
    except Exception:
        return (1.0, 1.0, 1.0)


def _safe_subset_and_save(doc: fitz.Document) -> bytes:
    """对嵌入字体做子集化压缩后导出 PDF 字节流，确保体积小巧且中文完整嵌入。"""
    try:
        doc.subset_fonts()
    except Exception:
        pass
    return doc.tobytes(deflate=True, garbage=3)


# ==================== 1. 像素级样式继承原位无损修改版 PDF ====================


def export_in_place_pdf(
    source_path: Path,
    replacements: list[dict[str, str]],
) -> bytes:
    """打开缓存的原 PDF，像素级提取原始排版参数并原位无痕替换为新文本。

    - 严禁使用 insert_textbox（避免自动缩放字号）；
    - 使用 fitz.TextWriter 从精确基线 (x0, origin_y) 按原始 size、color、line_height 绘制；
    - 自动继承冒号前缀加粗（如「团队验证：」「岗位匹配：」）；
    - 精准收紧遮罩并保护矢量图形与嵌入图片，绝不啃掉左侧蓝点或蓝条。
    """
    font_regular, font_bold = load_msyh_fonts()

    doc = fitz.open(str(source_path))
    try:
        if not replacements:
            return doc.tobytes(deflate=True)

        # 第一步：擦除前为所有页面收集精确的排版参数与遮罩区域
        page_edits: dict[int, list[dict[str, Any]]] = {}

        for rep in replacements:
            orig = str(rep.get("original_text") or "").strip()
            sugg = str(rep.get("suggestion") or "").strip()
            if not orig or orig == sugg:
                continue

            for p_idx in range(len(doc)):
                page = doc[p_idx]
                search_rects = page.search_for(orig)
                if not search_rects:
                    continue

                typo = _extract_exact_typography(page, search_rects, orig)
                page_edits.setdefault(p_idx, []).append(
                    {
                        "search_rects": search_rects,
                        "typo": typo,
                        "suggestion": sugg,
                    }
                )
                break

        if not page_edits:
            return doc.tobytes(deflate=True)

        graphics_none_flag = getattr(
            fitz, "PDF_REDACT_GRAPHICS_NONE", fitz.PDF_REDACT_LINE_ART_NONE
        )

        # 第二步：逐页精准遮罩擦除 + TextWriter 基线对齐绘制
        for p_idx, edits in page_edits.items():
            page = doc[p_idx]

            # 2a. 构造精确收紧的自适应背景色遮罩矩形（绝不碰左侧圆点与上下行，带底纹不留白补丁）
            for edit in edits:
                rects: list[fitz.Rect] = edit["search_rects"]
                typo: dict[str, Any] = edit["typo"]
                size: float = typo["size"]
                line_origins: list[float] = typo["line_origins"]

                for r, oy in zip(rects, line_origins):
                    redact_rect = fitz.Rect(
                        max(0.0, r.x0 - 0.2),
                        oy - size * 0.85,
                        r.x1 + 0.5,
                        oy + size * 0.25,
                    )
                    bg_fill = _sample_background_color(page, redact_rect)
                    page.add_redact_annot(redact_rect, fill=bg_fill)

            # 2b. 仅擦除文字，严格保护头像图片与蓝条/圆点矢量图形
            page.apply_redactions(
                images=fitz.PDF_REDACT_IMAGE_NONE,
                graphics=graphics_none_flag,
            )

            # 2c. 用 fitz.TextWriter 从精确 (x0, origin_y) 基线绘制，自动保留前缀加粗与原色
            for edit in edits:
                typo = edit["typo"]
                sugg: str = edit["suggestion"]
                size: float = typo["size"]
                body_color: tuple[float, float, float] = typo["body_color"]
                prefix_color: tuple[float, float, float] = typo["prefix_color"]
                line_height: float = typo["line_height"]
                max_x: float = typo["max_x"]
                wrap_start_x: float = typo["wrap_start_x"]

                # 判断是否需要前缀加粗（原文本有冒号前缀或首 span 为粗体，且新文本也含冒号前缀）
                segments: list[tuple[str, fitz.Font, tuple[float, float, float]]] = []
                sugg_prefix_match = _COLON_PREFIX_RE.match(sugg)
                if (typo["has_colon_prefix"] or typo["first_is_bold"]) and sugg_prefix_match and not typo["all_bold"]:
                    prefix_part = sugg_prefix_match.group(1)
                    rest_part = sugg_prefix_match.group(2)
                    segments.append((prefix_part, font_bold, prefix_color))
                    if rest_part:
                        segments.append((rest_part, font_regular, body_color))
                elif typo["all_bold"]:
                    segments.append((sugg, font_bold, prefix_color))
                else:
                    segments.append((sugg, font_regular, body_color))

                # 按颜色分组使用 TextWriter，保证前缀与正文颜色各自 100% 精确还原
                writers_by_color: dict[tuple[float, float, float], fitz.TextWriter] = {}
                cursor_x = typo["first_x0"]
                cursor_y = typo["first_origin_y"]

                for seg_text, seg_font, seg_color in segments:
                    tw = writers_by_color.get(seg_color)
                    if tw is None:
                        tw = fitz.TextWriter(page.rect)
                        writers_by_color[seg_color] = tw

                    run_buf = ""
                    run_start_x = cursor_x
                    run_width = 0.0

                    def _commit_run() -> None:
                        nonlocal run_buf, run_start_x, run_width
                        if run_buf:
                            tw.append(
                                fitz.Point(run_start_x, cursor_y),
                                run_buf,
                                font=seg_font,
                                fontsize=size,
                            )
                            run_buf = ""
                            run_width = 0.0

                    for ch in seg_text:
                        if ch == "\n":
                            _commit_run()
                            cursor_x = wrap_start_x
                            cursor_y += line_height
                            run_start_x = cursor_x
                            continue

                        ch_w = seg_font.text_length(ch, fontsize=size)
                        if cursor_x + ch_w > max_x and cursor_x > wrap_start_x + 1.0:
                            _commit_run()
                            cursor_x = wrap_start_x
                            cursor_y += line_height
                            run_start_x = cursor_x

                        run_buf += ch
                        run_width += ch_w
                        cursor_x += ch_w

                    _commit_run()

                for col, tw in writers_by_color.items():
                    tw.write_text(page, color=col)

        return _safe_subset_and_save(doc)
    finally:
        doc.close()


# ==================== 2. 原生批注版 PDF ====================


def _select_prioritized_issues(
    issues: list[dict[str, Any]], max_annots: int = DEFAULT_MAX_PDF_ANNOTS
) -> list[dict[str, Any]]:
    if len(issues) <= max_annots:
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
    selected = [item for _, item in ranked[:max_annots]]
    selected.sort(
        key=lambda item: (
            item.get("paragraph_index") if item.get("paragraph_index") is not None else 999999
        )
    )
    return selected


def _format_annot_content(issue: dict[str, Any]) -> str:
    group = str(issue.get("group") or "").strip()
    raw_cat = str(issue.get("category") or "").strip()
    sub_label = _SUB_CATEGORY_LABELS.get(raw_cat, raw_cat)
    if group and sub_label and group != sub_label:
        issue_type = f"{group}·{sub_label}"
    else:
        issue_type = group or sub_label or "质检建议"

    reason = str(issue.get("reason") or "建议复核此处内容或版面。").strip()
    suggestion = str(issue.get("suggestion") or "").strip()
    caption = str(issue.get("caption_suggestion") or "").strip()

    lines = [f"【{issue_type}】{reason}"]
    if suggestion:
        lines.append(f"修改建议：{suggestion}")
    if caption:
        lines.append(f"建议图注：{caption}")
    return "\n".join(lines)


def _extract_page_num(issue: dict[str, Any], total_pages: int) -> int | None:
    para_idx = issue.get("paragraph_index")
    if isinstance(para_idx, int) and 1 <= para_idx <= total_pages:
        return para_idx
    loc = str(issue.get("location_label") or "")
    m = re.search(r"第\s*(\d+)\s*页", loc)
    if m:
        p = int(m.group(1))
        if 1 <= p <= total_pages:
            return p
    return None


def export_annotated_pdf(
    source_path: Path,
    issues: list[dict[str, Any]],
    max_annots: int = DEFAULT_MAX_PDF_ANNOTS,
) -> bytes:
    """读取缓存原 PDF，添加原生文本高亮批注或右上角便签批注，原内容与排版一字不动。"""
    doc = fitz.open(str(source_path))
    try:
        total_pages = len(doc)
        if total_pages == 0:
            return doc.tobytes(deflate=True)

        target_issues = _select_prioritized_issues(issues, max_annots=max_annots)
        sticky_count_per_page: dict[int, int] = {}

        for issue in target_issues:
            page_num = _extract_page_num(issue, total_pages)
            original_text = str(issue.get("original_text") or "").strip()
            comment_body = _format_annot_content(issue)
            group = str(issue.get("group") or "")
            color = _GROUP_COLORS.get(group, (1.0, 0.88, 0.55))

            matched_page: fitz.Page | None = None
            matched_quads: list[Any] = []

            if original_text and len(original_text) >= 2:
                search_candidates = [original_text]
                if len(original_text) > 24:
                    search_candidates.append(original_text[:20])

                pages_to_search = (
                    [page_num - 1]
                    if page_num is not None
                    else list(range(total_pages))
                )

                for p_idx in pages_to_search:
                    page = doc[p_idx]
                    for query in search_candidates:
                        try:
                            quads = page.search_for(query, quads=True)
                        except Exception:
                            quads = []
                        if quads:
                            matched_page = page
                            matched_quads = quads[:6]
                            break
                    if matched_page is not None:
                        break

                if matched_page is None and page_num is not None:
                    for p_idx in range(total_pages):
                        if p_idx == page_num - 1:
                            continue
                        page = doc[p_idx]
                        try:
                            quads = page.search_for(search_candidates[0], quads=True)
                        except Exception:
                            quads = []
                        if quads:
                            matched_page = page
                            matched_quads = quads[:6]
                            break

            try:
                if matched_page is not None and matched_quads:
                    annot = matched_page.add_highlight_annot(matched_quads)
                    annot.set_colors(stroke=color)
                    annot.set_info(
                        title=COMMENT_AUTHOR,
                        subject=group or "AI质检",
                        content=comment_body,
                    )
                    annot.update()
                else:
                    target_p_idx = (page_num - 1) if page_num is not None else 0
                    page = doc[target_p_idx]
                    idx_on_page = sticky_count_per_page.get(target_p_idx, 0)
                    sticky_count_per_page[target_p_idx] = idx_on_page + 1

                    rect = page.rect
                    col_offset = (idx_on_page // 14) * 26
                    row_offset = (idx_on_page % 14) * 28
                    x = max(24.0, rect.width - 36.0 - col_offset)
                    y = min(rect.height - 36.0, 28.0 + row_offset)

                    annot = page.add_text_annot(
                        fitz.Point(x, y),
                        comment_body,
                        icon="Comment",
                    )
                    annot.set_colors(stroke=color)
                    annot.set_info(
                        title=COMMENT_AUTHOR,
                        subject=group or "AI质检",
                        content=comment_body,
                    )
                    annot.update()
            except Exception:
                continue

        return doc.tobytes(deflate=True)
    finally:
        doc.close()


# ==================== 3. 纯文本 / Markdown 重排净版 PDF ====================


def _wrap_cjk_line(text: str, font: fitz.Font, fontsize: float, max_width: float) -> list[str]:
    if not text:
        return [""]
    lines: list[str] = []
    buf = ""
    buf_width = 0.0
    for ch in text:
        ch_w = font.text_length(ch, fontsize=fontsize)
        if buf and buf_width + ch_w > max_width:
            lines.append(buf)
            buf = ch
            buf_width = ch_w
        else:
            buf += ch
            buf_width += ch_w
    if buf:
        lines.append(buf)
    return lines


def export_clean_pdf(text: str, title: str | None = None) -> bytes:
    """将纯文本 / Markdown 文本重排生成整洁的 A4 PDF（使用真实嵌入微软雅黑常规+粗体，绝不空白）。"""
    font_regular, font_bold = load_msyh_fonts()

    doc = fitz.open()
    try:
        page_width, page_height = fitz.paper_size("a4")
        margin_x = 56.0
        margin_top = 60.0
        margin_bottom = 56.0
        content_width = page_width - 2 * margin_x

        body_size = 11.0
        body_line_h = body_size * 1.65

        def _new_page() -> tuple[fitz.Page, fitz.TextWriter]:
            p = doc.new_page(width=page_width, height=page_height)
            return p, fitz.TextWriter(p.rect)

        page, tw = _new_page()
        cursor_y = margin_top

        def _flush_page() -> None:
            tw.write_text(page, color=(0.18, 0.2, 0.24))

        def _ensure_space(needed_h: float) -> None:
            nonlocal page, tw, cursor_y
            if cursor_y + needed_h > page_height - margin_bottom:
                _flush_page()
                page, tw = _new_page()
                cursor_y = margin_top

        if title and title.strip():
            title_size = 16.0
            title_lines = _wrap_cjk_line(title.strip(), font_bold, title_size, content_width)
            for tl in title_lines:
                _ensure_space(title_size * 1.6)
                tw.append(
                    fitz.Point(margin_x, cursor_y + title_size),
                    tl,
                    font=font_bold,
                    fontsize=title_size,
                )
                cursor_y += title_size * 1.5
            cursor_y += 4
            page.draw_line(
                fitz.Point(margin_x, cursor_y),
                fitz.Point(page_width - margin_x, cursor_y),
                color=(0.82, 0.85, 0.9),
                width=0.8,
            )
            cursor_y += 14

        raw_lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        for raw_line in raw_lines:
            stripped = raw_line.strip()
            if not stripped:
                cursor_y += body_line_h * 0.55
                continue

            heading_match = re.match(r"^(#{1,3})\s+(.+)$", stripped)
            if heading_match:
                level = len(heading_match.group(1))
                h_text = heading_match.group(2).strip()
                h_size = {1: 14.5, 2: 13.0, 3: 11.8}.get(level, 11.5)
                h_line_h = h_size * 1.55
                cursor_y += 6.0
                wrapped = _wrap_cjk_line(h_text, font_bold, h_size, content_width)
                for wl in wrapped:
                    _ensure_space(h_line_h)
                    tw.append(
                        fitz.Point(margin_x, cursor_y + h_size),
                        wl,
                        font=font_bold,
                        fontsize=h_size,
                    )
                    cursor_y += h_line_h
                cursor_y += 3.0
                continue

            indented = "　　" + stripped
            wrapped = _wrap_cjk_line(indented, font_regular, body_size, content_width)
            for wl in wrapped:
                _ensure_space(body_line_h)
                tw.append(
                    fitz.Point(margin_x, cursor_y + body_size),
                    wl,
                    font=font_regular,
                    fontsize=body_size,
                )
                cursor_y += body_line_h
            cursor_y += 4.0

        _flush_page()

        total_pages = len(doc)
        for idx, p in enumerate(doc, start=1):
            footer = f"- {idx} / {total_pages} -"
            f_w = font_regular.text_length(footer, fontsize=9.0)
            ftw = fitz.TextWriter(p.rect)
            ftw.append(
                fitz.Point((page_width - f_w) / 2, page_height - 28.0),
                footer,
                font=font_regular,
                fontsize=9.0,
            )
            ftw.write_text(p, color=(0.55, 0.58, 0.65))

        return _safe_subset_and_save(doc)
    finally:
        doc.close()
