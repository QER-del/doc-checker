"""Word (.docx) 底层排版深度体检模块。

基于 python-docx 解析文档样式、字体字号、缩进空格、空行与行距、
嵌入图片图注以及表格结构，输出文档统计概览与精准到段号的排版问题列表。
"""

from __future__ import annotations

import io
import re
from collections import Counter
from typing import Any

import docx
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Length
from docx.table import Table
from docx.text.paragraph import Paragraph

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
IMAGE_CAPTION_RE = re.compile(
    r"(?:^|[\s（(【\[])(?:图\s*[0-9一二三四五六七八九十]+(?:[.\-—]\s*\d+)?|Fig(?:ure)?\.?\s*\d+)",
    re.IGNORECASE,
)
TABLE_CAPTION_RE = re.compile(
    r"(?:^|[\s（(【\[])(?:表\s*[0-9一二三四五六七八九十]+(?:[.\-—]\s*\d+)?|Table\s*\d+)",
    re.IGNORECASE,
)
# 段首使用 2 个及以上半角空格或全角空格硬凑首行缩进
LEADING_SPACES_RE = re.compile(r"^([ \u3000]{2,})")
# 段内使用连续 3 个及以上半角空格或 2 个及以上全角空格硬凑对齐
INLINE_SPACES_RE = re.compile(r"(?<=\S)( {3,}|\u3000{2,})(?=\S)")

# 常见中文字体英文名映射，方便前端展示更直观
_FONT_ALIAS_MAP = {
    "SimSun": "宋体",
    "NSimSun": "新宋体",
    "SimHei": "黑体",
    "KaiTi": "楷体",
    "FangSong": "仿宋",
    "Microsoft YaHei": "微软雅黑",
    "DengXian": "等线",
    "STSong": "华文宋体",
    "STHeiti": "华文黑体",
    "STKaiti": "华文楷体",
    "STFangsong": "华文仿宋",
}


def _normalize_font_name(name: str | None) -> str | None:
    if not name:
        return None
    cleaned = name.strip()
    if not cleaned:
        return None
    return _FONT_ALIAS_MAP.get(cleaned, cleaned)


def _make_snippet(text: str, limit: int = 30) -> str:
    cleaned = re.sub(r"\s+", " ", text.strip())
    if not cleaned:
        return "[空白段落]"
    return cleaned if len(cleaned) <= limit else cleaned[:limit] + "…"


def _is_heading_paragraph(paragraph: docx.text.paragraph.Paragraph) -> bool:
    style_name = (paragraph.style.name if paragraph.style else "") or ""
    lower = style_name.lower()
    if (
        lower.startswith("heading")
        or lower.startswith("title")
        or lower.startswith("subtitle")
        or "标题" in style_name
        or "目录" in style_name
        or lower.startswith("toc")
    ):
        return True
    # 检查大纲级别 (outlineLvl)
    pPr = paragraph._p.pPr
    if pPr is not None and pPr.find(qn("w:outlineLvl")) is not None:
        return True
    return False


def _extract_rfonts_name(rPr: Any, prefer_cjk: bool) -> str | None:
    if rPr is None:
        return None
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return None
    order = (
        (qn("w:eastAsia"), qn("w:ascii"), qn("w:hAnsi"), qn("w:cs"))
        if prefer_cjk
        else (qn("w:ascii"), qn("w:hAnsi"), qn("w:eastAsia"), qn("w:cs"))
    )
    for attr in order:
        val = rFonts.get(attr)
        if val:
            return _normalize_font_name(val)
    return None


def _extract_rpr_size_pt(rPr: Any) -> float | None:
    if rPr is None:
        return None
    sz = rPr.find(qn("w:sz"))
    if sz is not None:
        val = sz.get(qn("w:val"))
        if val and val.isdigit():
            # w:sz 单位为半磅 (half-points)
            return round(int(val) / 2.0, 1)
    return None


def _get_doc_defaults(document: docx.Document) -> tuple[str | None, str | None, float | None]:
    """读取文档 docDefaults 中的默认中文字体、英文字体与默认字号。"""
    cjk_font: str | None = None
    ascii_font: str | None = None
    default_size: float | None = None

    styles_el = document.styles.element
    doc_defaults = styles_el.find(qn("w:docDefaults"))
    if doc_defaults is not None:
        rPrDefault = doc_defaults.find(qn("w:rPrDefault"))
        if rPrDefault is not None:
            rPr = rPrDefault.find(qn("w:rPr"))
            cjk_font = _extract_rfonts_name(rPr, prefer_cjk=True)
            ascii_font = _extract_rfonts_name(rPr, prefer_cjk=False)
            default_size = _extract_rpr_size_pt(rPr)

    # 兜底尝试 Normal 样式
    try:
        normal_style = document.styles["Normal"]
        rPr = normal_style.element.find(qn("w:rPr"))
        if not cjk_font:
            cjk_font = _extract_rfonts_name(rPr, prefer_cjk=True)
        if not ascii_font:
            ascii_font = _extract_rfonts_name(rPr, prefer_cjk=False)
        if default_size is None:
            default_size = _extract_rpr_size_pt(rPr)
    except KeyError:
        pass

    return cjk_font, ascii_font, default_size


def _resolve_from_style_chain(style: Any, prefer_cjk: bool) -> tuple[str | None, float | None]:
    font_name: str | None = None
    size_pt: float | None = None
    visited: set[int] = set()
    cur = style
    while cur is not None and id(cur) not in visited:
        visited.add(id(cur))
        rPr = cur.element.find(qn("w:rPr"))
        if font_name is None:
            font_name = _extract_rfonts_name(rPr, prefer_cjk=prefer_cjk)
        if size_pt is None:
            size_pt = _extract_rpr_size_pt(rPr)
        if font_name is not None and size_pt is not None:
            break
        cur = getattr(cur, "base_style", None)
    return font_name, size_pt


def _resolve_run_font_and_size(
    run: docx.text.run.Run,
    paragraph: docx.text.paragraph.Paragraph,
    doc_cjk_font: str | None,
    doc_ascii_font: str | None,
    doc_default_size: float | None,
) -> tuple[str, float | None]:
    """按 Word 样式继承优先级解析单个 run 的实际字体和字号。"""
    prefer_cjk = bool(CJK_RE.search(run.text))

    # 1. Run 自身属性
    rPr = run._r.rPr
    font_name = _extract_rfonts_name(rPr, prefer_cjk=prefer_cjk)
    if font_name is None and run.font.name:
        font_name = _normalize_font_name(run.font.name)

    size_pt: float | None = None
    if run.font.size is not None:
        size_pt = round(run.font.size.pt, 1)
    else:
        size_pt = _extract_rpr_size_pt(rPr)

    # 2. Run 字符样式链
    if (font_name is None or size_pt is None) and run.style is not None:
        s_font, s_size = _resolve_from_style_chain(run.style, prefer_cjk=prefer_cjk)
        font_name = font_name or s_font
        size_pt = size_pt if size_pt is not None else s_size

    # 3. 段落样式链
    if (font_name is None or size_pt is None) and paragraph.style is not None:
        p_font, p_size = _resolve_from_style_chain(paragraph.style, prefer_cjk=prefer_cjk)
        font_name = font_name or p_font
        size_pt = size_pt if size_pt is not None else p_size

    # 4. 文档默认样式
    if font_name is None:
        font_name = (doc_cjk_font if prefer_cjk else doc_ascii_font) or doc_cjk_font or doc_ascii_font or "默认字体"
    if size_pt is None:
        size_pt = doc_default_size

    return font_name, size_pt


def _count_paragraph_images(paragraph: docx.text.paragraph.Paragraph) -> int:
    """统计单个段落中嵌入的图片数量（兼容 DrawingML 与 VML 格式）。"""
    p_el = paragraph._p
    # DrawingML 图片通常包含 a:blip
    blips = p_el.findall(f".//{qn('a:blip')}")
    if blips:
        return len(blips)
    # 兼容旧版 Word VML 图片（使用完整 VML 命名空间 URI）
    vml_imgs = p_el.findall(".//{urn:schemas-microsoft-com:vml}imagedata")
    if vml_imgs:
        return len(vml_imgs)
    # 兜底检测 w:drawing 或 w:pict
    drawings = p_el.findall(f".//{qn('w:drawing')}")
    if drawings:
        return len(drawings)
    picts = p_el.findall(f".//{qn('w:pict')}")
    return len(picts)


def _resolve_line_spacing(paragraph: docx.text.paragraph.Paragraph) -> tuple[str, str]:
    """解析段落有效行距，返回 (规范化键, 人类可读描述)。"""
    pf = paragraph.paragraph_format
    spacing = pf.line_spacing
    rule = pf.line_spacing_rule

    # 若段落本身未设置，尝试从段落样式继承
    if spacing is None and rule is None and paragraph.style is not None:
        cur = paragraph.style
        visited: set[int] = set()
        while cur is not None and id(cur) not in visited:
            visited.add(id(cur))
            spf = getattr(cur, "paragraph_format", None)
            if spf is not None and (spf.line_spacing is not None or spf.line_spacing_rule is not None):
                spacing = spf.line_spacing
                rule = spf.line_spacing_rule
                break
            cur = getattr(cur, "base_style", None)

    if spacing is None and rule is None:
        return ("DEFAULT", "默认单倍行距")

    if rule == WD_LINE_SPACING.SINGLE:
        return ("MULTIPLE:1.0", "单倍行距")
    if rule == WD_LINE_SPACING.ONE_POINT_FIVE:
        return ("MULTIPLE:1.5", "1.5 倍行距")
    if rule == WD_LINE_SPACING.DOUBLE:
        return ("MULTIPLE:2.0", "2 倍行距")

    if isinstance(spacing, Length):
        pt = round(spacing.pt, 1)
        if rule == WD_LINE_SPACING.EXACTLY:
            return (f"EXACTLY:{pt}", f"固定值 {pt} 磅")
        if rule == WD_LINE_SPACING.AT_LEAST:
            return (f"AT_LEAST:{pt}", f"最小值 {pt} 磅")
        return (f"PT:{pt}", f"{pt} 磅行距")

    if isinstance(spacing, (int, float)):
        val = round(float(spacing), 2)
        return (f"MULTIPLE:{val}", f"{val} 倍行距")

    return ("DEFAULT", "默认行距")


def _analyze_table(table: docx.table.Table, table_num: int, anchor_para_idx: int, prev_text: str) -> list[dict[str, Any]]:
    """检查单个表格：空表、合并单元格/列网格异常、空白行以及上方缺失表题。"""
    issues: list[dict[str, Any]] = []
    snippet = f"[表格 {table_num}]"

    rows = table.rows
    if not rows:
        issues.append(
            {
                "paragraph_index": anchor_para_idx,
                "category": "table",
                "severity": "error",
                "snippet": snippet,
                "reason": f"表格 {table_num} 没有任何行，属于异常空表。",
                "suggestion": "删除该空表或补充完整表格数据。",
            }
        )
        return issues

    # 检查表格内容与空白行
    non_empty_cells = 0
    empty_row_count = 0
    first_cell_preview = ""

    for row in rows:
        row_texts = [cell.text.strip() for cell in row.cells]
        if any(row_texts):
            non_empty_cells += sum(1 for t in row_texts if t)
            if not first_cell_preview:
                first_cell_preview = " | ".join(t for t in row_texts if t)[:24]
        else:
            empty_row_count += 1

    if first_cell_preview:
        snippet = f"[表格 {table_num}] {first_cell_preview}" + ("…" if len(first_cell_preview) >= 24 else "")

    if non_empty_cells == 0:
        issues.append(
            {
                "paragraph_index": anchor_para_idx,
                "category": "table",
                "severity": "error",
                "snippet": snippet,
                "reason": f"表格 {table_num}（共 {len(rows)} 行）所有单元格均为空，属于空表。",
                "suggestion": "如不再需要请删除该空表，或补全表格内容。",
            }
        )
    elif empty_row_count >= 2:
        issues.append(
            {
                "paragraph_index": anchor_para_idx,
                "category": "table",
                "severity": "info",
                "snippet": snippet,
                "reason": f"表格 {table_num} 中包含 {empty_row_count} 行完全空白的行，可能是编辑遗留。",
                "suggestion": "检查并删除表格内多余的空白行，保持表格紧凑。",
            }
        )

    # 检查合并单元格导致的每行网格列数异常（通过底层 w:tr / w:tc / w:gridSpan）
    row_grid_widths: list[int] = []
    has_invalid_vmerge = False
    active_vmerge_cols: set[int] = set()

    for tr in table._tbl.findall(qn("w:tr")):
        width = 0
        trPr = tr.find(qn("w:trPr"))
        if trPr is not None:
            gb = trPr.find(qn("w:gridBefore"))
            if gb is not None and gb.get(qn("w:val"), "").isdigit():
                width += int(gb.get(qn("w:val")))

        col_cursor = width
        next_vmerge_cols: set[int] = set()
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            span = 1
            if tcPr is not None:
                gs = tcPr.find(qn("w:gridSpan"))
                if gs is not None and gs.get(qn("w:val"), "").isdigit():
                    span = int(gs.get(qn("w:val")))
                vm = tcPr.find(qn("w:vMerge"))
                if vm is not None:
                    vm_val = vm.get(qn("w:val"))
                    if vm_val == "restart":
                        next_vmerge_cols.add(col_cursor)
                    else:
                        # 续接纵向合并，但上一行该列并没有开启 vMerge
                        if col_cursor not in active_vmerge_cols:
                            has_invalid_vmerge = True
                        else:
                            next_vmerge_cols.add(col_cursor)
            width += span
            col_cursor += span

        if trPr is not None:
            ga = trPr.find(qn("w:gridAfter"))
            if ga is not None and ga.get(qn("w:val"), "").isdigit():
                width += int(ga.get(qn("w:val")))

        active_vmerge_cols = next_vmerge_cols
        row_grid_widths.append(width)

    unique_widths = set(row_grid_widths)
    if len(unique_widths) > 1 or has_invalid_vmerge:
        detail_parts = []
        if len(unique_widths) > 1:
            detail_parts.append(f"各行实际列跨度不统一（出现 {sorted(unique_widths)} 列）")
        if has_invalid_vmerge:
            detail_parts.append("存在孤立或错位的纵向合并单元格（vMerge）")
        issues.append(
            {
                "paragraph_index": anchor_para_idx,
                "category": "table",
                "severity": "error",
                "snippet": snippet,
                "reason": f"表格 {table_num} 存在合并单元格结构异常：{'；'.join(detail_parts)}。",
                "suggestion": "建议在 Word 中检查该表格的合并单元格边界，必要时拆分后重新规范合并。",
            }
        )

    # 检查表格上方是否缺少表题（如“表1 / 表 1 / Table 1”）
    if not prev_text or not TABLE_CAPTION_RE.search(prev_text):
        issues.append(
            {
                "paragraph_index": anchor_para_idx,
                "category": "table",
                "severity": "warning",
                "snippet": snippet,
                "reason": f"表格 {table_num} 上方未检测到「表1 / 表 1 / Table 1」等规范表题。",
                "suggestion": f"建议在表格 {table_num} 上方补充规范表题（例如「表 {table_num} 某某统计一览表」），并保持居中或统一对齐。",
            }
        )

    return issues


def iter_document_paragraphs(
    document: docx.Document,
) -> list[dict[str, Any]]:
    """按文档实际阅读顺序统一遍历普通段落与所有表格单元格内段落（含嵌套表格）。

    通过底层 XML 节点 id（w:tc 与 w:p）严格去重，避免合并单元格导致重复读取同一段文字或重复提取图片。
    每项返回：
    - paragraph: Paragraph 对象
    - in_table: bool（是否位于表格单元格内）
    - table_num: int | None（所属顶层表格编号，从 1 开始）
    - container_id: int（所属容器 ID，普通正文为 0，表格内为 id(tc)，用于区分跨单元格空行）
    """
    results: list[dict[str, Any]] = []
    seen_tcs: set[int] = set()
    seen_ps: set[int] = set()

    def _walk_table(tbl_el: Any, parent_part: Any, top_table_num: int) -> None:
        tbl_obj = Table(tbl_el, parent_part)
        for row in tbl_obj.rows:
            for cell in row.cells:
                tc_el = cell._tc
                tc_id = id(tc_el)
                if tc_id in seen_tcs:
                    continue
                seen_tcs.add(tc_id)
                for child in tc_el.iterchildren():
                    if child.tag == qn("w:p"):
                        p_id = id(child)
                        if p_id in seen_ps:
                            continue
                        seen_ps.add(p_id)
                        results.append(
                            {
                                "paragraph": Paragraph(child, cell),
                                "in_table": True,
                                "table_num": top_table_num,
                                "container_id": tc_id,
                            }
                        )
                    elif child.tag == qn("w:tbl"):
                        _walk_table(child, cell, top_table_num)

    top_table_counter = 0
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            p_id = id(child)
            if p_id in seen_ps:
                continue
            seen_ps.add(p_id)
            results.append(
                {
                    "paragraph": Paragraph(child, document),
                    "in_table": False,
                    "table_num": None,
                    "container_id": 0,
                }
            )
        elif child.tag == qn("w:tbl"):
            top_table_counter += 1
            _walk_table(child, document, top_table_counter)

    return results


def check_docx_document(content: bytes) -> dict[str, Any]:
    """对上传的 .docx 字节内容执行底层排版深度体检。

    按文档真实顺序同时扫描普通段落与表格单元格内的段落/图片（合并单元格自动去重），
    返回包含 `doc_stats`、`format_issues` 和 `paragraphs` 的字典。
    """
    document = docx.Document(io.BytesIO(content))
    doc_cjk_font, doc_ascii_font, doc_default_size = _get_doc_defaults(document)

    all_para_entries = iter_document_paragraphs(document)
    total_paragraphs = len(all_para_entries)
    table_count = len(document.tables)

    # 收集全文档统计与逐段元数据（已涵盖普通段落与去重后的表格单元格段落）
    all_font_chars: Counter[str] = Counter()
    body_font_chars: Counter[str] = Counter()
    body_size_chars: Counter[float] = Counter()
    body_spacing_counts: Counter[tuple[str, str]] = Counter()

    total_chars = 0
    total_images = 0

    para_records: list[dict[str, Any]] = []

    for idx, entry in enumerate(all_para_entries, start=1):
        para = entry["paragraph"]
        raw_text = para.text
        stripped = raw_text.strip()
        is_heading = _is_heading_paragraph(para)
        img_count = _count_paragraph_images(para)
        total_images += img_count

        visible_len = len(re.sub(r"\s+", "", raw_text))
        total_chars += visible_len

        para_fonts: Counter[str] = Counter()
        para_sizes: Counter[float] = Counter()

        for run in para.runs:
            run_visible = re.sub(r"\s+", "", run.text)
            if not run_visible:
                continue
            r_len = len(run_visible)
            font_name, size_pt = _resolve_run_font_and_size(
                run, para, doc_cjk_font, doc_ascii_font, doc_default_size
            )
            all_font_chars[font_name] += r_len
            para_fonts[font_name] += r_len
            if size_pt is not None:
                para_sizes[size_pt] += r_len

            if not is_heading:
                body_font_chars[font_name] += r_len
                if size_pt is not None:
                    body_size_chars[size_pt] += r_len

        spacing_key, spacing_label = _resolve_line_spacing(para)
        if stripped and not is_heading and img_count == 0:
            body_spacing_counts[(spacing_key, spacing_label)] += 1

        para_records.append(
            {
                "index": idx,
                "text": raw_text,
                "stripped": stripped,
                "is_heading": is_heading,
                "img_count": img_count,
                "in_table": entry["in_table"],
                "table_num": entry["table_num"],
                "container_id": entry["container_id"],
                "fonts": para_fonts,
                "sizes": para_sizes,
                "spacing_key": spacing_key,
                "spacing_label": spacing_label,
            }
        )

    # 计算字体占比统计
    total_font_chars = sum(all_font_chars.values())
    font_stats: list[dict[str, Any]] = []
    if total_font_chars > 0:
        for font_name, count in all_font_chars.most_common():
            pct = round(count * 100.0 / total_font_chars, 1)
            font_stats.append(
                {
                    "font": font_name,
                    "char_count": count,
                    "percentage": pct,
                }
            )

    main_body_font = (
        body_font_chars.most_common(1)[0][0]
        if body_font_chars
        else (font_stats[0]["font"] if font_stats else "未知")
    )
    main_body_size = body_size_chars.most_common(1)[0][0] if body_size_chars else None
    main_spacing = body_spacing_counts.most_common(1)[0][0] if body_spacing_counts else None

    format_issues: list[dict[str, Any]] = []

    # 1. 检测字体与字号混用 (font) & 2. 空格硬凑排版 (indent) & 3b. 行距异常 (spacing)
    for rec in para_records:
        idx = rec["index"]
        raw_text = rec["text"]
        stripped = rec["stripped"]
        snippet = _make_snippet(raw_text)

        if not stripped:
            continue

        # 1) 字体与字号混用（针对正文非标题段落）
        if not rec["is_heading"] and rec["fonts"]:
            abnormal_fonts = [
                f for f in rec["fonts"] if f != main_body_font
            ]
            if abnormal_fonts:
                fonts_desc = "、".join(abnormal_fonts[:3])
                format_issues.append(
                    {
                        "paragraph_index": idx,
                        "category": "font",
                        "severity": "warning",
                        "snippet": snippet,
                        "reason": f"该段混用了「{fonts_desc}」，与正文主流字体「{main_body_font}」不一致。",
                        "suggestion": f"建议选中该段（或全选正文）统一设置为「{main_body_font}」。",
                    }
                )

            # 仅在非图注/表题的正文段落里检查字号异常
            is_caption = bool(IMAGE_CAPTION_RE.search(stripped) or TABLE_CAPTION_RE.search(stripped))
            if main_body_size is not None and not is_caption and rec["sizes"]:
                abnormal_sizes = [
                    s for s in rec["sizes"] if abs(s - main_body_size) >= 0.5
                ]
                if abnormal_sizes:
                    sizes_desc = "、".join(f"{s}pt" for s in abnormal_sizes[:3])
                    format_issues.append(
                        {
                            "paragraph_index": idx,
                            "category": "font",
                            "severity": "info",
                            "snippet": snippet,
                            "reason": f"该段字号包含 {sizes_desc}，与正文主流字号 {main_body_size}pt 不一致。",
                            "suggestion": f"如非刻意强调，建议将正文统一调整为 {main_body_size}pt。",
                        }
                    )

        # 2) 空格硬凑排版 (indent)
        lead_match = LEADING_SPACES_RE.match(raw_text)
        if lead_match:
            space_len = len(lead_match.group(1))
            format_issues.append(
                {
                    "paragraph_index": idx,
                    "category": "indent",
                    "severity": "warning",
                    "snippet": snippet,
                    "reason": f"段首使用了 {space_len} 个空格硬凑缩进，未采用 Word 标准的段落首行缩进。",
                    "suggestion": "删除段首多余空格，在「段落」设置中统一配置「首行缩进 2 字符」。",
                }
            )

        inline_matches = list(INLINE_SPACES_RE.finditer(raw_text))
        if inline_matches:
            m0 = inline_matches[0]
            ctx_l = max(0, m0.start() - 4)
            ctx_r = min(len(raw_text), m0.end() + 4)
            example = raw_text[ctx_l:ctx_r].strip()
            format_issues.append(
                {
                    "paragraph_index": idx,
                    "category": "indent",
                    "severity": "warning",
                    "snippet": snippet,
                    "reason": f"段内存在 {len(inline_matches)} 处连续多个空格硬凑对齐（如「{example}」），跨设备打开易错位。",
                    "suggestion": "删除中间多余空格，建议使用制表位（Tab）或无边框表格实现对齐。",
                }
            )

        # 3b) 行距异常 (spacing) —— 至少有 3 个正文段落时才比较主流行距
        if (
            not rec["is_heading"]
            and rec["img_count"] == 0
            and main_spacing is not None
            and sum(body_spacing_counts.values()) >= 3
        ):
            main_key, main_label = main_spacing
            if rec["spacing_key"] != main_key:
                format_issues.append(
                    {
                        "paragraph_index": idx,
                        "category": "spacing",
                        "severity": "info",
                        "snippet": snippet,
                        "reason": f"该段行距为「{rec['spacing_label']}」，与正文主流行距「{main_label}」不一致。",
                        "suggestion": f"建议将正文段落行距统一设置为「{main_label}」，保证版面疏密均匀。",
                    }
                )

    # 3a) 检测同一容器（正文或同一单元格）内连续超过 2 个空白段落 (spacing)
    blank_run_start: int | None = None
    blank_run_len = 0
    blank_container_id: int | None = None

    def _flush_blank_run() -> None:
        if blank_run_start is not None and blank_run_len > 2:
            end_idx = blank_run_start + blank_run_len - 1
            format_issues.append(
                {
                    "paragraph_index": blank_run_start,
                    "category": "spacing",
                    "severity": "warning",
                    "snippet": f"[第 {blank_run_start}–{end_idx} 段连续空行]",
                    "reason": f"第 {blank_run_start} 段至第 {end_idx} 段存在连续 {blank_run_len} 个空白段落（用回车硬空行）。",
                    "suggestion": "删除多余空段落；如需拉开段间距或换页，请使用「段前/段后间距」或「分页符」。",
                }
            )

    for rec in para_records:
        is_blank = not rec["stripped"] and rec["img_count"] == 0
        if is_blank:
            if blank_run_start is not None and rec["container_id"] != blank_container_id:
                _flush_blank_run()
                blank_run_start = rec["index"]
                blank_run_len = 1
                blank_container_id = rec["container_id"]
            else:
                if blank_run_start is None:
                    blank_run_start = rec["index"]
                    blank_container_id = rec["container_id"]
                blank_run_len += 1
        else:
            _flush_blank_run()
            blank_run_start = None
            blank_run_len = 0
            blank_container_id = None
    _flush_blank_run()

    # 4) 检测图片缺失图注 (image)
    for i, rec in enumerate(para_records):
        if rec["img_count"] <= 0:
            continue
        idx = rec["index"]
        has_caption = bool(rec["stripped"] and IMAGE_CAPTION_RE.search(rec["stripped"]))
        if not has_caption:
            # 向后查找紧邻的非空段落（最多跳过 1 个空行）
            for lookahead in (1, 2):
                if i + lookahead < len(para_records):
                    next_rec = para_records[i + lookahead]
                    if next_rec["stripped"]:
                        if IMAGE_CAPTION_RE.search(next_rec["stripped"]):
                            has_caption = True
                        break
        if not has_caption:
            loc_tag = f"表格 {rec['table_num']} · " if rec["in_table"] and rec["table_num"] else ""
            snippet = _make_snippet(rec["text"]) if rec["stripped"] else f"[{loc_tag}第 {idx} 段嵌入图片]"
            format_issues.append(
                {
                    "paragraph_index": idx,
                    "category": "image",
                    "severity": "warning",
                    "snippet": snippet,
                    "reason": f"第 {idx} 段（{loc_tag}正文）包含 {rec['img_count']} 张嵌入图片，但紧邻下方未检测到「图1 / 图 1 / Figure」等规范图注。",
                    "suggestion": "建议在图片正下方补充规范图注（例如「图 1 某某示意图」），并保持居中对齐。",
                }
            )

    # 5) 按文档真实顺序遍历顶层段落与表格，检测表格规范 (table)
    table_map = {tbl._tbl: tbl for tbl in document.tables}
    p_el_to_index = {
        id(entry["paragraph"]._p): idx
        for idx, entry in enumerate(all_para_entries, start=1)
    }
    last_body_para_idx = 1
    table_counter = 0
    recent_non_empty_text = ""
    empty_gap_since_text = 0

    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            p_idx = p_el_to_index.get(id(child))
            if p_idx is not None:
                last_body_para_idx = p_idx
                p_text = para_records[p_idx - 1]["stripped"]
            else:
                p_text = ""
            if p_text:
                recent_non_empty_text = p_text
                empty_gap_since_text = 0
            else:
                empty_gap_since_text += 1
        elif child.tag == qn("w:tbl"):
            table_counter += 1
            tbl_obj = table_map.get(child)
            if tbl_obj is not None:
                prev_caption_candidate = recent_non_empty_text if empty_gap_since_text <= 2 else ""
                anchor_idx = max(1, last_body_para_idx)
                format_issues.extend(
                    _analyze_table(tbl_obj, table_counter, anchor_idx, prev_caption_candidate)
                )
            recent_non_empty_text = ""
            empty_gap_since_text = 0

    # 按段号升序排列，方便用户从头到尾回 Word 逐段修改
    format_issues.sort(key=lambda item: (item["paragraph_index"], item["category"]))

    doc_stats = {
        "total_paragraphs": total_paragraphs,
        "total_chars": total_chars,
        "table_count": table_count,
        "image_count": total_images,
        "main_font": main_body_font,
        "main_font_size_pt": main_body_size,
        "font_stats": font_stats,
    }

    return {
        "doc_stats": doc_stats,
        "format_issues": format_issues,
        "paragraphs": [(rec["index"], rec["text"]) for rec in para_records],
    }
