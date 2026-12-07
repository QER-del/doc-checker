"""图文可视化质检报告 (.html) 导出模块。

生成单文件离线可查看的独立 HTML5 审稿报告：内嵌原图预览与所有页面/图片缩略图 Base64、
综合评分进度条、文档结构指标、字体占比条与分类问题建议卡片，方便直接下载分享复盘。
"""

from __future__ import annotations

import datetime
import html
from typing import Any

_GROUP_ORDER = ["Word排版", "图文视觉", "标点规范", "错别字与语病", "AI味与套话"]

_GROUP_BADGE_COLORS = {
    "Word排版": ("#eef2ff", "#4338ca", "#c7d2fe"),
    "图文视觉": ("#f0f9ff", "#0369a1", "#bae6fd"),
    "标点规范": ("#fffbeb", "#b45309", "#fde68a"),
    "错别字与语病": ("#fff1f2", "#be123c", "#fecdd3"),
    "AI味与套话": ("#f5f3ff", "#6d28d9", "#ddd6fe"),
}

_SEVERITY_STYLES = {
    "error": ("错误", "#ffe4e6", "#be123c"),
    "high": ("严重", "#ffe4e6", "#be123c"),
    "warning": ("警告", "#fef3c7", "#92400e"),
    "medium": ("中等", "#fef3c7", "#92400e"),
    "info": ("提示", "#e0f2fe", "#0369a1"),
    "low": ("建议", "#f1f5f9", "#475569"),
}

_FONT_BAR_COLORS = [
    "#6366f1",
    "#10b981",
    "#f59e0b",
    "#f43f5e",
    "#0ea5e9",
    "#8b5cf6",
    "#94a3b8",
]

_SUB_CATEGORY_LABELS = {
    "font": "字体字号",
    "indent": "空格缩进",
    "spacing": "空行/空白页",
    "image": "图片图注",
    "table": "表格规范",
    "vision": "GLM-4V 视觉审查",
    "md_heading": "标题层级",
    "md_link": "空链接/图片",
    "md_codeblock": "代码块闭合",
}


def _esc(val: Any) -> str:
    return html.escape(str(val if val is not None else ""), quote=True)


def export_html_report(
    *,
    filename: str,
    mode: str,
    check_mode: str,
    ai_flavor_score: int,
    ai_flavor_comment: str,
    visual_score: int | None,
    doc_stats: dict[str, Any] | None,
    issues: list[dict[str, Any]],
) -> bytes:
    """渲染独立离线可查看的图文可视化质检报告 HTML 字节流。"""
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    is_image = mode == "image"

    if is_image:
        score = max(0, min(100, int(visual_score if visual_score is not None else 80)))
        score_title = "图片视觉与文字综合评分"
        if score >= 80:
            score_color, score_label = "#10b981", "画面优秀"
        elif score >= 60:
            score_color, score_label = "#f59e0b", "有优化空间"
        else:
            score_color, score_label = "#f43f5e", "建议优化重制"
    else:
        score = max(0, min(100, int(ai_flavor_score or 0)))
        score_title = "AI 味综合评分"
        if score <= 30:
            score_color, score_label = "#10b981", "人味十足"
        elif score <= 65:
            score_color, score_label = "#f59e0b", "略带模板腔"
        else:
            score_color, score_label = "#f43f5e", "AI 味较浓"

    mode_text = {
        "docx": "Word (.docx) 全链路体检",
        "pdf": "PDF 深度与视觉体检",
        "image": "图片多模态视觉体检",
        "md": "Markdown 规范体检",
        "txt": "纯文本文件体检",
        "text": "纯文本质检",
    }.get(mode, "文档质检")

    check_mode_text = "全量检测（逐段深查）" if check_mode == "full" else "快速抽检（首中尾抽样）"

    # 文档概览区块
    stats_html = ""
    if doc_stats:
        preview_b64 = doc_stats.get("preview_base64") or ""
        preview_block = (
            f'<div class="preview-box"><img src="{_esc(preview_b64)}" alt="原图预览" /></div>'
            if preview_b64.startswith("data:image/")
            else ""
        )

        if mode == "pdf":
            tiles = [
                ("总页数", doc_stats.get("total_pages") or doc_stats.get("total_paragraphs") or 0),
                ("提取字数", f'{int(doc_stats.get("total_chars") or 0):,}'),
                ("嵌入图片", doc_stats.get("image_count") or 0),
                ("主流字体", doc_stats.get("main_font") or "未知"),
            ]
        elif mode == "image":
            tiles = [
                ("图片宽度", f'{doc_stats.get("image_width") or 0} px'),
                ("图片高度", f'{doc_stats.get("image_height") or 0} px'),
                ("图片格式", doc_stats.get("image_format") or "IMAGE"),
                ("识别字数", doc_stats.get("total_chars") or 0),
            ]
        elif mode == "md":
            tiles = [
                ("总行数", doc_stats.get("total_paragraphs") or 0),
                ("总字数", f'{int(doc_stats.get("total_chars") or 0):,}'),
                ("标题数", doc_stats.get("heading_count") or 0),
                ("代码块数", doc_stats.get("code_block_count") or 0),
            ]
        else:
            tiles = [
                ("总段落数", doc_stats.get("total_paragraphs") or 0),
                ("总字数", f'{int(doc_stats.get("total_chars") or 0):,}'),
                ("表格数量", doc_stats.get("table_count") or 0),
                ("嵌入图片", doc_stats.get("image_count") or 0),
            ]

        tiles_html = "".join(
            f'<div class="stat-tile"><div class="stat-label">{_esc(lbl)}</div><div class="stat-val">{_esc(val)}</div></div>'
            for lbl, val in tiles
        )

        font_stats = doc_stats.get("font_stats") or []
        font_html = ""
        if font_stats:
            bar_segs = "".join(
                f'<div style="width:{max(float(f.get("percentage", 0)), 1)}%;background:{_FONT_BAR_COLORS[i % len(_FONT_BAR_COLORS)]}"></div>'
                for i, f in enumerate(font_stats)
            )
            legend_items = "".join(
                f'<span class="font-chip"><i style="background:{_FONT_BAR_COLORS[i % len(_FONT_BAR_COLORS)]}"></i>{_esc(f.get("font"))} <b>{_esc(f.get("percentage"))}%</b></span>'
                for i, f in enumerate(font_stats)
            )
            font_html = f"""
            <div class="font-section">
              <div class="sub-title">全文档字体分布</div>
              <div class="font-bar">{bar_segs}</div>
              <div class="font-legend">{legend_items}</div>
            </div>
            """

        stats_html = f"""
        <section class="card">
          <h2>文档结构概览</h2>
          {preview_block}
          <div class="stat-grid">{tiles_html}</div>
          {font_html}
        </section>
        """

    # 分组问题卡片
    groups_html_parts: list[str] = []
    for grp in _GROUP_ORDER:
        grp_issues = [i for i in issues if i.get("group") == grp]
        if not grp_issues:
            continue
        bg, fg, bd = _GROUP_BADGE_COLORS.get(grp, ("#f1f5f9", "#334155", "#cbd5e1"))

        cards_parts: list[str] = []
        for item in grp_issues:
            loc = item.get("location_label") or (
                f"第 {item['paragraph_index']} 段"
                if item.get("paragraph_index") is not None
                else ""
            )
            loc_html = f'<span class="loc-tag">{_esc(loc)}</span>' if loc else ""
            raw_cat = str(item.get("category") or "")
            sub_label = _SUB_CATEGORY_LABELS.get(raw_cat, raw_cat)
            sub_html = (
                f'<span class="sub-tag">{_esc(sub_label)}</span>'
                if sub_label and sub_label != grp
                else ""
            )
            sev_key = str(item.get("severity") or "medium").lower()
            sev_label, sev_bg, sev_fg = _SEVERITY_STYLES.get(sev_key, _SEVERITY_STYLES["medium"])
            sev_html = f'<span class="sev-tag" style="background:{sev_bg};color:{sev_fg}">{_esc(sev_label)}</span>'

            thumb_b64 = item.get("thumbnail_base64") or ""
            thumb_html = (
                f'<div class="thumb-wrap"><img src="{_esc(thumb_b64)}" alt="缩略图" /></div>'
                if thumb_b64.startswith("data:image/")
                else ""
            )

            orig = str(item.get("original_text") or "")
            sugg = str(item.get("suggestion") or "")
            reason = str(item.get("reason") or "")
            caption = str(item.get("caption_suggestion") or "")
            snippet = str(item.get("snippet") or "")

            if orig:
                detail_html = f"""
                <div class="diff-grid">
                  <div class="diff-orig"><div class="diff-label">原文片段</div><div class="orig-txt">{_esc(orig)}</div></div>
                  <div class="diff-sugg"><div class="diff-label">建议修改</div><div class="sugg-txt">{_esc(sugg)}</div></div>
                </div>
                <p class="reason"><strong>原因：</strong>{_esc(reason)}</p>
                """
            else:
                snippet_html = f'<div class="snippet">{_esc(snippet)}</div>' if snippet else ""
                caption_html = (
                    f'<div class="caption-box"><strong>建议图注：</strong>{_esc(caption)}</div>'
                    if caption
                    else ""
                )
                detail_html = f"""
                {snippet_html}
                <p class="reason"><strong>问题：</strong>{_esc(reason)}</p>
                <div class="sugg-box"><strong>修改建议：</strong>{_esc(sugg)}</div>
                {caption_html}
                """

            cards_parts.append(
                f"""
                <article class="issue-card">
                  <div class="issue-head">
                    {loc_html}
                    <span class="grp-tag" style="background:{bg};color:{fg};border-color:{bd}">{_esc(grp)}</span>
                    {sub_html}
                    {sev_html}
                  </div>
                  <div class="issue-body {'has-thumb' if thumb_html else ''}">
                    {thumb_html}
                    <div class="issue-content">{detail_html}</div>
                  </div>
                </article>
                """
            )

        groups_html_parts.append(
            f"""
            <section class="card">
              <h2>{_esc(grp)} <span class="count-pill">{len(grp_issues)} 处</span></h2>
              <div class="issue-list">{''.join(cards_parts)}</div>
            </section>
            """
        )

    if not groups_html_parts:
        groups_html_parts.append(
            '<section class="card empty-ok">太棒了！本次质检未发现明显问题。</section>'
        )

    full_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>文稿与排版质检报告 - {_esc(filename)}</title>
  <style>
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      padding: 28px 16px 60px;
      background: #f8fafc;
      color: #1e293b;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Microsoft YaHei", sans-serif;
      line-height: 1.65;
    }}
    .container {{ max-width: 960px; margin: 0 auto; display: flex; flex-direction: column; gap: 20px; }}
    .header {{
      background: linear-gradient(135deg, #4f46e5, #0ea5e9);
      color: #fff;
      border-radius: 18px;
      padding: 26px 28px;
      box-shadow: 0 10px 25px rgba(79, 70, 229, 0.18);
    }}
    .header h1 {{ margin: 0 0 8px; font-size: 22px; letter-spacing: -0.01em; }}
    .meta-row {{ display: flex; flex-wrap: wrap; gap: 10px 18px; font-size: 13px; opacity: 0.92; }}
    .card {{
      background: #fff;
      border-radius: 16px;
      padding: 22px 24px;
      border: 1px solid #e2e8f0;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }}
    .card h2 {{
      margin: 0 0 14px;
      font-size: 16px;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 8px;
    }}
    .count-pill {{
      font-size: 12px;
      font-weight: 600;
      background: #eef2ff;
      color: #4338ca;
      padding: 2px 9px;
      border-radius: 999px;
    }}
    .score-head {{ display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 10px; }}
    .score-num {{ font-size: 28px; font-weight: 800; color: #0f172a; }}
    .score-badge {{
      display: inline-block;
      margin-left: 8px;
      padding: 2px 10px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 600;
      color: #fff;
      background: {score_color};
    }}
    .progress-track {{ height: 10px; background: #e2e8f0; border-radius: 999px; overflow: hidden; }}
    .progress-fill {{ height: 100%; width: {score}%; background: {score_color}; border-radius: 999px; }}
    .comment-box {{
      margin-top: 14px;
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 12px 14px;
      font-size: 14px;
      color: #334155;
    }}
    .preview-box {{
      margin-bottom: 16px;
      background: #f1f5f9;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 12px;
      text-align: center;
    }}
    .preview-box img {{ max-width: 100%; max-height: 380px; border-radius: 8px; background: #fff; }}
    .stat-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; }}
    .stat-tile {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 12px; padding: 12px 14px; }}
    .stat-label {{ font-size: 12px; color: #64748b; }}
    .stat-val {{ font-size: 20px; font-weight: 700; color: #0f172a; margin-top: 2px; }}
    .font-section {{ margin-top: 16px; padding-top: 14px; border-top: 1px solid #f1f5f9; }}
    .sub-title {{ font-size: 12px; font-weight: 600; color: #475569; margin-bottom: 8px; }}
    .font-bar {{ display: flex; height: 10px; border-radius: 999px; overflow: hidden; background: #e2e8f0; }}
    .font-legend {{ display: flex; flex-wrap: wrap; gap: 8px; margin-top: 10px; }}
    .font-chip {{
      display: inline-flex; align-items: center; gap: 6px; font-size: 12px;
      background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 4px 10px;
    }}
    .font-chip i {{ width: 9px; height: 9px; border-radius: 2px; display: inline-block; }}
    .issue-list {{ display: flex; flex-direction: column; gap: 12px; }}
    .issue-card {{ border: 1px solid #e2e8f0; border-radius: 12px; padding: 14px 16px; background: #fff; }}
    .issue-head {{ display: flex; flex-wrap: wrap; align-items: center; gap: 6px; margin-bottom: 10px; }}
    .loc-tag {{ background: #0f172a; color: #fff; font-size: 12px; font-weight: 700; padding: 2px 8px; border-radius: 6px; }}
    .grp-tag {{ font-size: 12px; font-weight: 600; padding: 2px 8px; border-radius: 6px; border: 1px solid; }}
    .sub-tag {{ font-size: 11px; background: #f1f5f9; color: #475569; padding: 2px 7px; border-radius: 6px; }}
    .sev-tag {{ font-size: 11px; font-weight: 600; padding: 2px 7px; border-radius: 6px; }}
    .issue-body.has-thumb {{ display: flex; gap: 14px; align-items: flex-start; flex-wrap: wrap; }}
    .thumb-wrap {{ width: 140px; flex-shrink: 0; border: 1px solid #e2e8f0; border-radius: 10px; overflow: hidden; background: #f8fafc; }}
    .thumb-wrap img {{ width: 100%; height: 110px; object-fit: contain; display: block; background: #fff; }}
    .issue-content {{ flex: 1; min-width: 220px; }}
    .diff-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 10px; margin-bottom: 8px; }}
    .diff-orig {{ background: #fff1f2; border: 1px solid #fecdd3; border-radius: 8px; padding: 8px 10px; font-size: 13px; }}
    .diff-sugg {{ background: #ecfdf5; border: 1px solid #a7f3d0; border-radius: 8px; padding: 8px 10px; font-size: 13px; }}
    .diff-label {{ font-size: 11px; font-weight: 600; color: #64748b; margin-bottom: 3px; }}
    .orig-txt {{ text-decoration: line-through; color: #881337; word-break: break-all; }}
    .sugg-txt {{ font-weight: 600; color: #065f46; word-break: break-all; }}
    .snippet {{
      background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 7px 10px;
      font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 12px; color: #334155; margin-bottom: 8px;
    }}
    .reason {{ margin: 0 0 8px; font-size: 13px; color: #334155; }}
    .sugg-box {{
      background: #ecfdf5; border: 1px solid #d1fae5; border-radius: 8px; padding: 8px 10px;
      font-size: 13px; color: #065f46;
    }}
    .caption-box {{
      margin-top: 8px; background: #f0f9ff; border: 1px solid #bae6fd; border-radius: 8px;
      padding: 8px 10px; font-size: 13px; color: #0c4a6e;
    }}
    .empty-ok {{ text-align: center; color: #059669; font-weight: 600; padding: 36px; }}
    .footer {{ text-align: center; font-size: 12px; color: #94a3b8; margin-top: 8px; }}
    @media print {{
      body {{ background: #fff; padding: 0; }}
      .card {{ box-shadow: none; break-inside: avoid; }}
    }}
  </style>
</head>
<body>
  <div class="container">
    <header class="header">
      <h1>文稿与排版质检可视化报告</h1>
      <div class="meta-row">
        <span>文档：{_esc(filename)}</span>
        <span>类型：{_esc(mode_text)}</span>
        <span>模式：{_esc(check_mode_text)}</span>
        <span>发现问题：{len(issues)} 处</span>
        <span>生成时间：{_esc(now_str)}</span>
      </div>
    </header>

    <section class="card">
      <div class="score-head">
        <div>
          <strong style="font-size:15px;">{_esc(score_title)}</strong>
          <span class="score-badge">{_esc(score_label)}</span>
        </div>
        <div><span class="score-num">{score}</span> <span style="color:#94a3b8;font-size:13px;">/ 100</span></div>
      </div>
      <div class="progress-track"><div class="progress-fill"></div></div>
      <div class="comment-box">{_esc(ai_flavor_comment or "已完成质检。")}</div>
    </section>

    {stats_html}
    {''.join(groups_html_parts)}

    <footer class="footer">由「文稿与排版质检工具」生成 · 单文件离线可查看，支持浏览器直接打印为 PDF</footer>
  </div>
</body>
</html>
"""
    return full_html.encode("utf-8")
