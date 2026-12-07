"""文稿与排版质检工具 - FastAPI 后端入口。

提供：
- POST /api/check：纯文本质检（支持 quick / full 模式）
- POST /api/check-docx：Word (.docx) 三合一深度质检 + 原文件临时缓存
- POST /api/export：多格式导出（原 Word 无损替换导出 / 纯文本生成整洁 Word / Markdown / TXT）
- POST /api/parse-file：文档纯文本提取
"""

from __future__ import annotations

import asyncio
import io
import os
import re
import secrets
import time
import urllib.parse
import uuid
from collections.abc import AsyncIterator, Awaitable, Callable
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Literal

import docx
import uvicorn
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, Request, Response, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from pydantic import BaseModel, Field
from pypdf import PdfReader

from ai_service import CheckMode, check_with_ai_async
from docx_annotator import DEFAULT_MAX_COMMENTS, create_annotated_docx
from docx_checker import check_docx_document, iter_document_paragraphs
from multi_format_checker import (
    check_image_document_async,
    check_markdown_document,
    check_pdf_document_async,
)
from pdf_exporter import (
    DEFAULT_MAX_PDF_ANNOTS,
    export_annotated_pdf,
    export_clean_pdf,
    export_in_place_pdf,
)
from report_exporter import export_html_report
from rules import check_hard_rules
from vision_service import check_docx_vision_async

BACKEND_DIR = Path(__file__).resolve().parent
FRONTEND_PAGE = BACKEND_DIR.parent / "frontend" / "index.html"
TEMP_UPLOAD_DIR = BACKEND_DIR / "temp_uploads"
load_dotenv(BACKEND_DIR / ".env", override=False)
ACCESS_CODE = os.getenv("ACCESS_CODE", "").encode("utf-8")


@asynccontextmanager
async def lifespan(_: FastAPI) -> AsyncIterator[None]:
    TEMP_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    yield


app = FastAPI(
    title="文稿与排版质检工具 API",
    description="一站式结合 Word 底层格式体检、正则标点规范、DeepSeek 快速/全量质检与无损多格式导出。",
    version="2.1.0",
    lifespan=lifespan,
)


@app.middleware("http")
async def require_access_code(
    request: Request, call_next: Callable[[Request], Awaitable[Response]]
) -> Response:
    if ACCESS_CODE and request.method == "POST":
        submitted_code = urllib.parse.unquote_to_bytes(request.headers.get("X-Access-Code", ""))
        if not secrets.compare_digest(submitted_code, ACCESS_CODE):
            return JSONResponse(status_code=401, content={"detail": "请输入正确的访问口令。"})
    return await call_next(request)


# CORS 放在口令校验外层，让本地 file: 页面也能读取 401 和下载文件名。
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition"],
)

_TEMP_MAX_AGE_SECONDS = 6 * 3600  # 临时缓存保留 6 小时
_TEMP_MAX_FILES = 50
_FILE_ID_RE = re.compile(r"^[0-9a-fA-F]{32}$")

IssueGroup = Literal["Word排版", "图文视觉", "标点规范", "错别字与语病", "AI味与套话"]


class CheckRequest(BaseModel):
    text: str = Field(..., description="待质检的文章内容")
    mode: CheckMode = Field("quick", description="检测模式：quick（快速抽检）或 full（全量检测）")


class UnifiedIssueItem(BaseModel):
    group: IssueGroup
    category: str
    severity: Literal["high", "medium", "low", "error", "warning", "info"] = "medium"
    paragraph_index: int | None = None
    location_label: str | None = None
    original_text: str = ""
    snippet: str = ""
    advice: str = ""
    replacement_text: str = ""
    suggestion: str = ""
    reason: str
    source: Literal["docx", "pdf", "md", "rule", "ai", "vision"] = "rule"
    thumbnail_base64: str | None = None
    caption_suggestion: str | None = None


class FontStatItem(BaseModel):
    font: str
    char_count: int
    percentage: float


class DocStats(BaseModel):
    doc_type: str = "docx"
    total_pages: int | None = None
    total_paragraphs: int = 0
    total_chars: int = 0
    table_count: int = 0
    image_count: int = 0
    image_width: int | None = None
    image_height: int | None = None
    image_format: str | None = None
    preview_base64: str | None = None
    heading_count: int | None = None
    code_block_count: int | None = None
    main_font: str = ""
    main_font_size_pt: float | None = None
    font_stats: list[FontStatItem] = Field(default_factory=list)


class ChunkInfo(BaseModel):
    total_chunks: int = 1
    checked_chunks: int = 1
    check_mode: CheckMode = "quick"


class CheckSummary(BaseModel):
    total_issues: int
    docx_issues: int = 0
    rule_issues: int = 0
    ai_issues: int = 0
    vision_issues: int = 0


class CheckResponse(BaseModel):
    mode: Literal["text", "docx", "pdf", "image", "md", "txt"] = "text"
    check_mode: CheckMode = "quick"
    file_id: str | None = None
    filename: str | None = None
    extracted_text: str | None = None
    ai_flavor_score: int
    ai_flavor_comment: str
    visual_score: int | None = None
    chunk_info: ChunkInfo = Field(default_factory=ChunkInfo)
    doc_stats: DocStats | None = None
    issues: list[UnifiedIssueItem]
    summary: CheckSummary


class ParseFileResponse(BaseModel):
    filename: str
    text: str
    char_count: int


class ReplacementItem(BaseModel):
    original_text: str
    suggestion: str


class ExportRequest(BaseModel):
    format: Literal[
        "docx",
        "annotated_docx",
        "pdf",
        "annotated_pdf",
        "html_report",
        "md",
        "txt",
    ] = Field(..., description="导出格式")
    text: str = Field("", description="修改后的纯文本内容")
    file_id: str | None = Field(None, description="上传 Word/PDF 质检时返回的临时文件 ID")
    filename: str | None = Field(None, description="建议导出文件的基础名称")
    replacements: list[ReplacementItem] = Field(
        default_factory=list,
        description="用户在前端点击采纳修改的替换记录列表",
    )
    issues: list[dict] = Field(
        default_factory=list,
        description="用于 annotated_docx / annotated_pdf / html_report 的问题列表",
    )
    # 以下为 html_report 可选元数据
    mode: str = "text"
    check_mode: str = "quick"
    ai_flavor_score: int = 0
    ai_flavor_comment: str = ""
    visual_score: int | None = None
    doc_stats: dict | None = None
    max_comments: int = Field(DEFAULT_MAX_COMMENTS, ge=1, le=500)


class ExportAnnotatedRequest(BaseModel):
    file_id: str = Field(..., description="上传 Word 质检时返回的临时文件 ID")
    filename: str | None = Field(None, description="原文档名称")
    issues: list[dict] = Field(default_factory=list, description="需要写入批注的问题列表")
    max_comments: int = Field(DEFAULT_MAX_COMMENTS, ge=1, le=500)


_ALLOWED_EXTENSIONS = {".docx", ".txt", ".pdf", ".md"}
_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}
_CHECK_FILE_EXTENSIONS = _ALLOWED_EXTENSIONS | _IMAGE_EXTENSIONS
_MAX_FILE_SIZE_BYTES = 20 * 1024 * 1024  # 20 MB


def _cleanup_temp_uploads() -> None:
    """自动清理过期或超出数量上限的临时上传文件，防止磁盘堆积。"""
    if not TEMP_UPLOAD_DIR.exists():
        return
    now = time.time()
    files: list[tuple[float, Path]] = []
    for f in TEMP_UPLOAD_DIR.iterdir():
        if not f.is_file():
            continue
        try:
            mtime = f.stat().st_mtime
            if now - mtime > _TEMP_MAX_AGE_SECONDS:
                f.unlink(missing_ok=True)
            else:
                files.append((mtime, f))
        except OSError:
            continue

    # 若仍超过最大文件数，按修改时间清理最早的文件
    if len(files) > _TEMP_MAX_FILES:
        files.sort(key=lambda item: item[0])
        for _, old_file in files[: len(files) - _TEMP_MAX_FILES]:
            try:
                old_file.unlink(missing_ok=True)
            except OSError:
                pass


def _save_temp_file(content: bytes, suffix: str) -> str:
    """将原始上传文件（.docx / .pdf）缓存至 backend/temp_uploads/ 并返回唯一 file_id。"""
    _cleanup_temp_uploads()
    file_id = uuid.uuid4().hex
    target = TEMP_UPLOAD_DIR / f"{file_id}{suffix}"
    target.write_bytes(content)
    return file_id


def _get_temp_file_path(file_id: str | None, suffix: str) -> Path | None:
    """校验并返回缓存的原文件路径，防止路径穿越。"""
    if not file_id or not _FILE_ID_RE.match(file_id):
        return None
    path = TEMP_UPLOAD_DIR / f"{file_id}{suffix}"
    return path if path.is_file() else None


def _save_temp_docx(content: bytes) -> str:
    return _save_temp_file(content, ".docx")


def _get_temp_docx_path(file_id: str | None) -> Path | None:
    return _get_temp_file_path(file_id, ".docx")


def _replace_in_paragraph_preserve_runs(
    paragraph: docx.text.paragraph.Paragraph,
    original_text: str,
    suggestion: str,
) -> bool:
    """在单个 Word 段落中原地替换文本，最大程度保留原有样式、字体与嵌入图片。"""
    if not original_text or original_text not in paragraph.text:
        return False

    # 1. 优先尝试在单个 run 内直接替换（完全不破坏任何相邻 run 和图片）
    for run in paragraph.runs:
        if original_text in run.text:
            run.text = run.text.replace(original_text, suggestion, 1)
            return True

    # 2. 若目标文本跨多个 run，精确计算起止 run 区间并保留首 run 样式
    runs = paragraph.runs
    if not runs:
        return False

    full_text = "".join(r.text for r in runs)
    start_pos = full_text.find(original_text)
    if start_pos == -1:
        return False
    end_pos = start_pos + len(original_text)

    cursor = 0
    replaced_started = False
    for run in runs:
        r_text = run.text
        r_len = len(r_text)
        r_start = cursor
        r_end = cursor + r_len
        cursor = r_end

        if r_end <= start_pos or r_start >= end_pos:
            continue

        # 当前 run 与 [start_pos, end_pos) 有重叠
        local_start = max(0, start_pos - r_start)
        local_end = min(r_len, end_pos - r_start)
        if not replaced_started:
            run.text = r_text[:local_start] + suggestion + r_text[local_end:]
            replaced_started = True
        else:
            run.text = r_text[:local_start] + r_text[local_end:]

    return replaced_started


def _iter_all_table_paragraphs(tables: list[docx.table.Table]):
    """递归遍历文档表格（含嵌套表格）中的所有段落。"""
    seen_cells: set[int] = set()
    for table in tables:
        for row in table.rows:
            for cell in row.cells:
                # 合并单元格在 python-docx 中会多次出现，按底层 _tc 去重
                tc_id = id(cell._tc)
                if tc_id in seen_cells:
                    continue
                seen_cells.add(tc_id)
                for p in cell.paragraphs:
                    yield p
                if cell.tables:
                    yield from _iter_all_table_paragraphs(cell.tables)


def _apply_replacements_to_docx(
    source_path: Path, replacements: list[ReplacementItem]
) -> bytes:
    """读取缓存原 .docx，遍历正文段落与表格原地替换所有采纳项，无损保留图片表格与样式。"""
    document = docx.Document(str(source_path))

    for rep in replacements:
        orig = rep.original_text
        sugg = rep.suggestion
        if not orig or orig == sugg:
            continue

        replaced = False
        for para in document.paragraphs:
            if _replace_in_paragraph_preserve_runs(para, orig, sugg):
                replaced = True
                break

        if not replaced:
            for para in _iter_all_table_paragraphs(document.tables):
                if _replace_in_paragraph_preserve_runs(para, orig, sugg):
                    break

    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def _create_clean_docx_from_text(text: str) -> bytes:
    """将纯文本生成排版整洁的新 Word 文档（统一宋体、12pt 小四、1.5 倍行距、首行缩进 2 字符）。"""
    document = docx.Document()

    normal_style = document.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    rPr = normal_style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(
            f'<w:rFonts {nsdecls("w")} w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        )
        rPr.append(rFonts)
    else:
        rFonts.set(qn("w:eastAsia"), "宋体")

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for line in lines:
        p = document.add_paragraph()
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(4)
        stripped = line.strip()
        if stripped:
            p.paragraph_format.first_line_indent = Pt(24)
            run = p.add_run(stripped)
            run.font.name = "Times New Roman"
            run.font.size = Pt(12)
            rrPr = run._r.get_or_add_rPr()
            rrFonts = rrPr.find(qn("w:rFonts"))
            if rrFonts is None:
                rrFonts = parse_xml(
                    f'<w:rFonts {nsdecls("w")} w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
                )
                rrPr.append(rrFonts)
            else:
                rrFonts.set(qn("w:eastAsia"), "宋体")

    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def _build_content_disposition(download_name: str) -> str:
    """构造同时兼容 ASCII 与 UTF-8 中文文件名的 Content-Disposition 头。"""
    encoded = urllib.parse.quote(download_name)
    ascii_fallback = re.sub(r"[^\x20-\x7e]", "_", download_name)
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}'


def _map_ai_category_to_group(category: str) -> IssueGroup:
    if category in ("错别字", "语病"):
        return "错别字与语病"
    return "AI味与套话"


def _find_paragraph_index(
    paragraphs: list[tuple[int, str]], target: str
) -> tuple[int | None, str]:
    """根据 AI 返回的 original_text 反查其在 Word 文档中的段号与段前预览。"""
    if not target:
        return None, ""
    for para_idx, para_text in paragraphs:
        if target in para_text:
            cleaned = para_text.strip()
            snippet = cleaned if len(cleaned) <= 30 else cleaned[:30] + "…"
            return para_idx, snippet
    probe = target.strip()[:12]
    if probe:
        for para_idx, para_text in paragraphs:
            if probe in para_text:
                cleaned = para_text.strip()
                snippet = cleaned if len(cleaned) <= 30 else cleaned[:30] + "…"
                return para_idx, snippet
    return None, target[:30] + ("…" if len(target) > 30 else "")


def _extract_txt(content: bytes) -> str:
    for encoding in ("utf-8-sig", "gb18030", "gbk"):
        try:
            text = content.decode(encoding)
            return text.replace("\r\n", "\n").replace("\r", "\n")
        except UnicodeDecodeError:
            continue
    return content.decode("utf-8", errors="replace").replace("\r\n", "\n").replace("\r", "\n")


def _extract_docx(content: bytes) -> str:
    """按文档顺序提取 .docx 中普通段落与表格单元格内的纯文本（自动去重合并单元格）。"""
    document = docx.Document(io.BytesIO(content))
    entries = iter_document_paragraphs(document)
    return "\n".join(entry["paragraph"].text for entry in entries)


def _extract_pdf(content: bytes) -> str:
    reader = PdfReader(io.BytesIO(content))
    pages_text: list[str] = []
    for page in reader.pages:
        page_text = (page.extract_text() or "").strip()
        if page_text:
            pages_text.append(page_text)
    return "\n\n".join(pages_text)


@app.get("/", response_class=FileResponse, include_in_schema=False)
def index_page() -> FileResponse:
    return FileResponse(FRONTEND_PAGE, media_type="text/html; charset=utf-8")


@app.get("/api/health")
def health_check() -> dict[str, str]:
    """健康检查接口。"""
    return {"status": "ok"}


@app.post("/api/parse-file", response_model=ParseFileResponse)
async def parse_file(file: UploadFile = File(...)) -> ParseFileResponse:
    """解析上传的 .docx / .txt / .pdf 文件并提取纯文本。"""
    filename = file.filename or "untitled"
    ext = Path(filename).suffix.lower()
    if ext not in _ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"不支持的文件格式「{ext or '未知'}」，仅支持 .docx、.txt、.pdf 格式。",
        )

    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="上传的文件内容为空。")
    if len(content) > _MAX_FILE_SIZE_BYTES:
        raise HTTPException(status_code=400, detail="文件过大，请上传不超过 20MB 的文档。")

    try:
        if ext == ".txt":
            text = _extract_txt(content)
        elif ext == ".docx":
            text = _extract_docx(content)
        else:
            text = _extract_pdf(content)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"解析文件「{filename}」失败，请确认文件未损坏且未加密：{exc}",
        ) from exc

    if not text or not text.strip():
        hint = "（如果是扫描版图片 PDF，暂不支持 OCR 提取）" if ext == ".pdf" else ""
        raise HTTPException(
            status_code=400,
            detail=f"未能从文件「{filename}」中提取到有效文字内容{hint}。",
        )

    return ParseFileResponse(
        filename=filename,
        text=text,
        char_count=len(text),
    )


@app.post("/api/check", response_model=CheckResponse)
async def check_document(payload: CheckRequest) -> CheckResponse:
    """纯文本质检接口：全量执行 rules.py + 按 mode(quick/full) 执行 DeepSeek AI 语义检测。"""
    text = payload.text
    check_mode: CheckMode = payload.mode
    if not text or not text.strip():
        raise HTTPException(status_code=400, detail="请输入需要质检的文章内容。")

    raw_rule_issues = check_hard_rules(text)
    rule_issues = [
        UnifiedIssueItem(
            group="标点规范",
            category=item["category"],
            severity=item["severity"],
            original_text=item["original_text"],
            snippet=item["original_text"],
            advice=item["reason"],
            replacement_text=item["suggestion"],
            suggestion=item["suggestion"],
            reason=item["reason"],
            source="rule",
        )
        for item in raw_rule_issues
    ]

    try:
        ai_result = await check_with_ai_async(text, mode=check_mode)
    except ValueError as exc:
        raise HTTPException(status_code=500, detail="DeepSeek 服务配置异常，请联系管理员。") from exc
    except Exception as exc:
        raise HTTPException(
            status_code=502,
            detail="调用 DeepSeek AI 服务失败，请稍后重试。",
        ) from exc

    ai_issues = [
        UnifiedIssueItem(
            group=_map_ai_category_to_group(item["category"]),
            category=item["category"],
            severity=item["severity"],
            original_text=item["original_text"],
            snippet=item["original_text"],
            advice=item.get("advice") or item.get("suggestion") or "",
            replacement_text=item.get("replacement_text") or "",
            suggestion=item.get("replacement_text") or item.get("advice") or item.get("suggestion") or "",
            reason=item["reason"],
            source="ai",
        )
        for item in ai_result.get("issues", [])
    ]

    merged_issues = ai_issues + rule_issues
    chunk_info = ChunkInfo(**(ai_result.get("chunk_info") or {"check_mode": check_mode}))

    return CheckResponse(
        mode="text",
        check_mode=check_mode,
        file_id=None,
        ai_flavor_score=ai_result["ai_flavor_score"],
        ai_flavor_comment=ai_result["ai_flavor_comment"],
        chunk_info=chunk_info,
        doc_stats=None,
        issues=merged_issues,
        summary=CheckSummary(
            total_issues=len(merged_issues),
            docx_issues=0,
            rule_issues=len(rule_issues),
            ai_issues=len(ai_issues),
        ),
    )


async def _run_docx_pipeline(
    content: bytes,
    filename: str,
    mode: CheckMode,
    enable_vision: bool,
) -> CheckResponse:
    """内部复用：执行 .docx 全链路体检（底层排版 + 标点 + DeepSeek + 可选 GLM-4V）。"""
    file_id = _save_temp_docx(content)

    try:
        docx_result = check_docx_document(content)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"解析 Word 文档「{filename}」失败，请确认文件未损坏且未加密：{exc}",
        ) from exc

    paragraphs: list[tuple[int, str]] = docx_result["paragraphs"]
    full_text = "\n".join(p_text for _, p_text in paragraphs)

    docx_issues = [
        UnifiedIssueItem(
            group="Word排版",
            category=item["category"],
            severity=item["severity"],
            paragraph_index=item["paragraph_index"],
            original_text="",
            snippet=item["snippet"],
            advice=item["suggestion"],
            replacement_text="",
            suggestion=item["suggestion"],
            reason=item["reason"],
            source="docx",
        )
        for item in docx_result["format_issues"]
    ]

    rule_issues: list[UnifiedIssueItem] = []
    for para_idx, para_text in paragraphs:
        if not para_text or not para_text.strip():
            continue
        for hit in check_hard_rules(para_text):
            if hit["category"] == "排版规范":
                continue
            cleaned = para_text.strip()
            snippet = cleaned if len(cleaned) <= 30 else cleaned[:30] + "…"
            rule_issues.append(
                UnifiedIssueItem(
                    group="标点规范",
                    category=hit["category"],
                    severity=hit["severity"],
                    paragraph_index=para_idx,
                    original_text=hit["original_text"],
                    snippet=snippet,
                    advice=hit["reason"],
                    replacement_text=hit["suggestion"],
                    suggestion=hit["suggestion"],
                    reason=hit["reason"],
                    source="rule",
                )
            )

    ai_issues: list[UnifiedIssueItem] = []
    vision_issues: list[UnifiedIssueItem] = []

    async def _run_vision_safely() -> list[dict]:
        if not enable_vision:
            return []
        try:
            return await check_docx_vision_async(content, mode=mode)
        except Exception:
            return [
                {
                    "paragraph_index": 1,
                    "category": "vision",
                    "severity": "info",
                    "snippet": "[多模态视觉体检]",
                    "reason": "多模态图文体检发生异常，已自动跳过。",
                    "suggestion": "请检查网络或 ZHIPU_API_KEY 配置后重试。",
                    "thumbnail_base64": "",
                    "caption_suggestion": "",
                }
            ]

    if full_text.strip():
        try:
            ai_result, raw_vision = await asyncio.gather(
                check_with_ai_async(full_text, mode=mode),
                _run_vision_safely(),
            )
        except ValueError as exc:
            raise HTTPException(status_code=500, detail="DeepSeek 服务配置异常，请联系管理员。") from exc
        except Exception as exc:
            raise HTTPException(
                status_code=502,
                detail="调用 DeepSeek AI 服务失败，请稍后重试。",
            ) from exc

        for item in ai_result.get("issues", []):
            para_idx, snippet = _find_paragraph_index(paragraphs, item["original_text"])
            ai_issues.append(
                UnifiedIssueItem(
                    group=_map_ai_category_to_group(item["category"]),
                    category=item["category"],
                    severity=item["severity"],
                    paragraph_index=para_idx,
                    original_text=item["original_text"],
                    snippet=snippet,
                    advice=item.get("advice") or item.get("suggestion") or "",
                    replacement_text=item.get("replacement_text") or "",
                    suggestion=item.get("replacement_text") or item.get("advice") or item.get("suggestion") or "",
                    reason=item["reason"],
                    source="ai",
                )
            )
        ai_score = ai_result["ai_flavor_score"]
        ai_comment = ai_result["ai_flavor_comment"]
        chunk_info = ChunkInfo(**(ai_result.get("chunk_info") or {"check_mode": mode}))
    else:
        raw_vision = await _run_vision_safely()
        ai_score = 0
        ai_comment = "该 Word 文档未提取到可供 AI 分析的正文文字。"
        chunk_info = ChunkInfo(total_chunks=0, checked_chunks=0, check_mode=mode)

    for v_item in raw_vision:
        vision_issues.append(
            UnifiedIssueItem(
                group="图文视觉",
                category="vision",
                severity=v_item.get("severity", "info"),
                paragraph_index=v_item.get("paragraph_index"),
                original_text="",
                snippet=v_item.get("snippet", "[图片视觉审查]"),
                advice=v_item.get("advice") or v_item.get("suggestion") or "",
                replacement_text="",
                suggestion=v_item.get("suggestion", ""),
                reason=v_item.get("reason", ""),
                source="vision",
                thumbnail_base64=v_item.get("thumbnail_base64") or None,
                caption_suggestion=v_item.get("caption_suggestion") or None,
            )
        )

    merged_issues = docx_issues + vision_issues + rule_issues + ai_issues
    merged_issues.sort(
        key=lambda x: (x.paragraph_index if x.paragraph_index is not None else 999999, x.group)
    )

    stats_payload = dict(docx_result["doc_stats"])
    stats_payload["doc_type"] = "docx"

    return CheckResponse(
        mode="docx",
        check_mode=mode,
        file_id=file_id,
        filename=filename,
        extracted_text=full_text,
        ai_flavor_score=ai_score,
        ai_flavor_comment=ai_comment,
        chunk_info=chunk_info,
        doc_stats=DocStats(**stats_payload),
        issues=merged_issues,
        summary=CheckSummary(
            total_issues=len(merged_issues),
            docx_issues=len(docx_issues),
            rule_issues=len(rule_issues),
            ai_issues=len(ai_issues),
            vision_issues=len(vision_issues),
        ),
    )


async def _run_pdf_pipeline(
    content: bytes,
    filename: str,
    mode: CheckMode,
    enable_vision: bool,
) -> CheckResponse:
    """执行 PDF 深度质检：页数/字体分布 + 空白页/字体混用 + 页面 GLM-4V 视觉审查 + 标点与 DeepSeek 文本质检。"""
    file_id = _save_temp_file(content, ".pdf")
    try:
        pdf_result = await check_pdf_document_async(
            content, mode=mode, enable_vision=enable_vision
        )
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"解析 PDF 文档「{filename}」失败，请确认文件未损坏且未加密：{exc}",
        ) from exc

    full_text: str = pdf_result["full_text"]
    page_texts: list[tuple[int, str]] = pdf_result["page_texts"]

    format_issues = [
        UnifiedIssueItem(
            group="Word排版",
            category=item["category"],
            severity=item["severity"],
            paragraph_index=item.get("paragraph_index"),
            location_label=item.get("location_label"),
            original_text="",
            snippet=item["snippet"],
            advice=item["suggestion"],
            replacement_text="",
            suggestion=item["suggestion"],
            reason=item["reason"],
            source="pdf",
        )
        for item in pdf_result["format_issues"]
    ]

    vision_issues = [
        UnifiedIssueItem(
            group="图文视觉",
            category="vision",
            severity=item.get("severity", "info"),
            paragraph_index=item.get("paragraph_index"),
            location_label=item.get("location_label"),
            original_text="",
            snippet=item.get("snippet", "[PDF 页面视觉审查]"),
            advice=item.get("advice") or item.get("suggestion") or "",
            replacement_text="",
            suggestion=item.get("suggestion", ""),
            reason=item.get("reason", ""),
            source="vision",
            thumbnail_base64=item.get("thumbnail_base64") or None,
            caption_suggestion=item.get("caption_suggestion") or None,
        )
        for item in pdf_result["vision_issues"]
    ]

    # 按页抽查中英文标点规范
    rule_issues: list[UnifiedIssueItem] = []
    for page_num, p_text in page_texts:
        if not p_text.strip():
            continue
        for hit in check_hard_rules(p_text):
            if hit["category"] == "排版规范":
                continue
            rule_issues.append(
                UnifiedIssueItem(
                    group="标点规范",
                    category=hit["category"],
                    severity=hit["severity"],
                    paragraph_index=page_num,
                    location_label=f"第 {page_num} 页",
                    original_text=hit["original_text"],
                    snippet=hit["original_text"],
                    advice=hit["reason"],
                    replacement_text=hit["suggestion"],
                    suggestion=hit["suggestion"],
                    reason=hit["reason"],
                    source="rule",
                )
            )

    ai_issues: list[UnifiedIssueItem] = []
    if full_text.strip():
        try:
            ai_result = await check_with_ai_async(full_text, mode=mode)
        except ValueError as exc:
            raise HTTPException(status_code=500, detail="DeepSeek 服务配置异常，请联系管理员。") from exc
        except Exception as exc:
            raise HTTPException(
                status_code=502,
                detail="调用 DeepSeek AI 服务失败，请稍后重试。",
            ) from exc

        for item in ai_result.get("issues", []):
            p_num, snippet = _find_paragraph_index(page_texts, item["original_text"])
            ai_issues.append(
                UnifiedIssueItem(
                    group=_map_ai_category_to_group(item["category"]),
                    category=item["category"],
                    severity=item["severity"],
                    paragraph_index=p_num,
                    location_label=f"第 {p_num} 页" if p_num else None,
                    original_text=item["original_text"],
                    snippet=snippet,
                    advice=item.get("advice") or item.get("suggestion") or "",
                    replacement_text=item.get("replacement_text") or "",
                    suggestion=item.get("replacement_text") or item.get("advice") or item.get("suggestion") or "",
                    reason=item["reason"],
                    source="ai",
                )
            )
        ai_score = ai_result["ai_flavor_score"]
        ai_comment = ai_result["ai_flavor_comment"]
        chunk_info = ChunkInfo(**(ai_result.get("chunk_info") or {"check_mode": mode}))
    else:
        ai_score = 0
        ai_comment = "该 PDF 未提取到可选中正文文字（可能为纯扫描件），已通过多模态视觉引擎完成页面审查。"
        chunk_info = ChunkInfo(total_chunks=0, checked_chunks=0, check_mode=mode)

    merged_issues = format_issues + vision_issues + rule_issues + ai_issues
    merged_issues.sort(
        key=lambda x: (x.paragraph_index if x.paragraph_index is not None else 999999, x.group)
    )

    return CheckResponse(
        mode="pdf",
        check_mode=mode,
        file_id=file_id,
        filename=filename,
        extracted_text=full_text,
        ai_flavor_score=ai_score,
        ai_flavor_comment=ai_comment,
        chunk_info=chunk_info,
        doc_stats=DocStats(**pdf_result["doc_stats"]),
        issues=merged_issues,
        summary=CheckSummary(
            total_issues=len(merged_issues),
            docx_issues=len(format_issues),
            rule_issues=len(rule_issues),
            ai_issues=len(ai_issues),
            vision_issues=len(vision_issues),
        ),
    )


async def _run_image_pipeline(content: bytes, filename: str) -> CheckResponse:
    """执行图片多模态视觉与错别字/排版体检。"""
    try:
        img_result = await check_image_document_async(content, filename)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"图片体检失败：{exc}") from exc

    vision_issues = [
        UnifiedIssueItem(
            group="图文视觉",
            category="vision",
            severity=item.get("severity", "info"),
            paragraph_index=None,
            location_label=item.get("location_label") or "整图审查",
            original_text="",
            snippet=item.get("snippet", "[图片审查]"),
            suggestion=item.get("suggestion", ""),
            reason=item.get("reason", ""),
            source="vision",
            thumbnail_base64=item.get("thumbnail_base64") or None,
            caption_suggestion=item.get("caption_suggestion") or None,
        )
        for item in img_result["vision_issues"]
    ]

    return CheckResponse(
        mode="image",
        check_mode="quick",
        file_id=None,
        filename=filename,
        extracted_text=img_result.get("extracted_text") or "",
        ai_flavor_score=0,
        ai_flavor_comment=img_result["overall_comment"],
        visual_score=img_result["visual_score"],
        chunk_info=ChunkInfo(total_chunks=1, checked_chunks=1, check_mode="quick"),
        doc_stats=DocStats(**img_result["doc_stats"]),
        issues=vision_issues,
        summary=CheckSummary(
            total_issues=len(vision_issues),
            vision_issues=len(vision_issues),
        ),
    )


async def _run_markdown_or_txt_pipeline(
    content: bytes,
    filename: str,
    ext: str,
    mode: CheckMode,
) -> CheckResponse:
    """执行 .md 或 .txt 文件的语法/标点/DeepSeek 全文质检。"""
    text = _extract_txt(content)
    if not text.strip():
        raise HTTPException(status_code=400, detail=f"文件「{filename}」内容为空。")

    is_md = ext == ".md"
    md_issues: list[UnifiedIssueItem] = []
    doc_stats: DocStats | None = None

    if is_md:
        md_res = check_markdown_document(text)
        doc_stats = DocStats(**md_res["doc_stats"])
        md_issues = [
            UnifiedIssueItem(
                group="Word排版",
                category=item["category"],
                severity=item["severity"],
                paragraph_index=item.get("paragraph_index"),
                location_label=item.get("location_label"),
                original_text=item.get("original_text", ""),
                snippet=item.get("snippet", ""),
                advice=item["reason"],
                replacement_text=item["suggestion"] if item["category"] == "md_heading" else "",
                suggestion=item["suggestion"],
                reason=item["reason"],
                source="md",
            )
            for item in md_res["format_issues"]
        ]
    else:
        lines = text.split("\n")
        doc_stats = DocStats(
            doc_type="txt",
            total_paragraphs=len(lines),
            total_chars=len(re.sub(r"\s+", "", text)),
            main_font="纯文本文档",
        )

    rule_issues = [
        UnifiedIssueItem(
            group="标点规范",
            category=item["category"],
            severity=item["severity"],
            original_text=item["original_text"],
            snippet=item["original_text"],
            advice=item["reason"],
            replacement_text=item["suggestion"],
            suggestion=item["suggestion"],
            reason=item["reason"],
            source="rule",
        )
        for item in check_hard_rules(text)
    ]

    try:
        ai_result = await check_with_ai_async(text, mode=mode)
    except ValueError as exc:
        raise HTTPException(status_code=500, detail="DeepSeek 服务配置异常，请联系管理员。") from exc
    except Exception as exc:
        raise HTTPException(
            status_code=502,
            detail="调用 DeepSeek AI 服务失败，请稍后重试。",
        ) from exc

    ai_issues = [
        UnifiedIssueItem(
            group=_map_ai_category_to_group(item["category"]),
            category=item["category"],
            severity=item["severity"],
            original_text=item["original_text"],
            snippet=item["original_text"],
            advice=item.get("advice") or item.get("suggestion") or "",
            replacement_text=item.get("replacement_text") or "",
            suggestion=item.get("replacement_text") or item.get("advice") or item.get("suggestion") or "",
            reason=item["reason"],
            source="ai",
        )
        for item in ai_result.get("issues", [])
    ]

    merged_issues = md_issues + ai_issues + rule_issues
    chunk_info = ChunkInfo(**(ai_result.get("chunk_info") or {"check_mode": mode}))

    return CheckResponse(
        mode="md" if is_md else "txt",
        check_mode=mode,
        file_id=None,
        filename=filename,
        extracted_text=text,
        ai_flavor_score=ai_result["ai_flavor_score"],
        ai_flavor_comment=ai_result["ai_flavor_comment"],
        chunk_info=chunk_info,
        doc_stats=doc_stats,
        issues=merged_issues,
        summary=CheckSummary(
            total_issues=len(merged_issues),
            docx_issues=len(md_issues),
            rule_issues=len(rule_issues),
            ai_issues=len(ai_issues),
        ),
    )


@app.post("/api/check-docx", response_model=CheckResponse)
async def check_docx(
    file: UploadFile = File(...),
    mode: CheckMode = Form("quick"),
    enable_vision: bool = Form(False),
) -> CheckResponse:
    """Word (.docx) 全链路深度质检接口（保留向后兼容）。"""
    filename = file.filename or "untitled.docx"
    ext = Path(filename).suffix.lower()
    if ext != ".docx":
        raise HTTPException(
            status_code=400,
            detail=f"Word 深度体检仅支持 .docx 格式文件（当前为「{ext or '未知'}」）。",
        )

    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="上传的 Word 文件内容为空。")
    if len(content) > _MAX_FILE_SIZE_BYTES:
        raise HTTPException(status_code=400, detail="文件过大，请上传不超过 20MB 的 .docx 文档。")

    return await _run_docx_pipeline(content, filename, mode=mode, enable_vision=enable_vision)


@app.post("/api/check-file", response_model=CheckResponse)
async def check_file(
    file: UploadFile = File(...),
    mode: CheckMode = Form("quick"),
    enable_vision: bool = Form(True),
) -> CheckResponse:
    """统一多格式文件质检入口：自动按后缀分发至 .docx / .pdf / 图片 / .md / .txt 深度质检管线。"""
    filename = file.filename or "untitled"
    ext = Path(filename).suffix.lower()
    if ext not in _CHECK_FILE_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"暂不支持「{ext or '未知'}」格式，支持 .docx、.pdf、.md、.txt 以及 .png/.jpg/.jpeg/.webp 图片。",
        )

    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="上传的文件内容为空。")
    if len(content) > _MAX_FILE_SIZE_BYTES:
        raise HTTPException(status_code=400, detail="文件过大，请上传不超过 20MB 的文件。")

    if ext == ".docx":
        return await _run_docx_pipeline(content, filename, mode=mode, enable_vision=enable_vision)
    if ext == ".pdf":
        return await _run_pdf_pipeline(content, filename, mode=mode, enable_vision=enable_vision)
    if ext in _IMAGE_EXTENSIONS:
        return await _run_image_pipeline(content, filename)
    return await _run_markdown_or_txt_pipeline(content, filename, ext=ext, mode=mode)


@app.post("/api/export")
async def export_document(payload: ExportRequest) -> StreamingResponse:
    """全能多格式导出接口：支持 docx / annotated_docx / pdf / annotated_pdf / html_report / md / txt。"""
    _cleanup_temp_uploads()

    base_name = Path(payload.filename).stem if payload.filename else "质检润色文稿"
    safe_base = re.sub(r'[\\/:*?"<>|]+', "_", base_name).strip() or "质检润色文稿"

    if payload.format == "annotated_docx":
        cached_path = _get_temp_docx_path(payload.file_id)
        if cached_path is None:
            raise HTTPException(
                status_code=404,
                detail="原 Word 缓存文件不存在或已过期，请重新上传质检后再导出批注版。",
            )
        try:
            annotated_bytes = create_annotated_docx(
                cached_path, payload.issues, max_comments=payload.max_comments
            )
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"生成 Word 批注版失败：{exc}") from exc
        download_name = f"{safe_base}_批注审稿版.docx"
        return StreamingResponse(
            io.BytesIO(annotated_bytes),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": _build_content_disposition(download_name)},
        )

    if payload.format == "annotated_pdf":
        cached_pdf = _get_temp_file_path(payload.file_id, ".pdf")
        if cached_pdf is None:
            raise HTTPException(
                status_code=404,
                detail="原 PDF 缓存文件不存在或已过期，请重新上传该 PDF 质检后再导出批注版。",
            )
        try:
            pdf_bytes = export_annotated_pdf(
                cached_pdf,
                payload.issues,
                max_annots=min(payload.max_comments, DEFAULT_MAX_PDF_ANNOTS),
            )
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"生成 PDF 批注版失败：{exc}") from exc
        download_name = f"{safe_base}_批注审稿版.pdf"
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": _build_content_disposition(download_name)},
        )

    if payload.format == "pdf":
        cached_pdf = _get_temp_file_path(payload.file_id, ".pdf")
        if cached_pdf is not None:
            # 上传了原 PDF：直接原位无损修改，绝不新建空白文档破坏原 UI 与排版
            try:
                pdf_bytes = export_in_place_pdf(
                    cached_pdf,
                    [r.model_dump() for r in payload.replacements],
                )
            except Exception as exc:
                raise HTTPException(
                    status_code=500, detail=f"原位无损修改 PDF 失败：{exc}"
                ) from exc
            download_name = f"{safe_base}_无损修改版.pdf"
        else:
            # 纯文本 / Markdown 模式：使用真实中文字体重排生成净版 PDF
            if not payload.text.strip():
                raise HTTPException(status_code=400, detail="没有可导出的正文内容。")
            try:
                pdf_bytes = export_clean_pdf(payload.text, title=safe_base)
            except Exception as exc:
                raise HTTPException(status_code=500, detail=f"生成净版 PDF 失败：{exc}") from exc
            download_name = f"{safe_base}.pdf"
        return StreamingResponse(
            io.BytesIO(pdf_bytes),
            media_type="application/pdf",
            headers={"Content-Disposition": _build_content_disposition(download_name)},
        )

    if payload.format == "html_report":
        try:
            html_bytes = export_html_report(
                filename=payload.filename or "质检文稿",
                mode=payload.mode,
                check_mode=payload.check_mode,
                ai_flavor_score=payload.ai_flavor_score,
                ai_flavor_comment=payload.ai_flavor_comment,
                visual_score=payload.visual_score,
                doc_stats=payload.doc_stats,
                issues=payload.issues,
            )
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"生成图文可视化报告失败：{exc}") from exc
        download_name = f"{safe_base}_图文质检报告.html"
        return StreamingResponse(
            io.BytesIO(html_bytes),
            media_type="text/html; charset=utf-8",
            headers={"Content-Disposition": _build_content_disposition(download_name)},
        )

    if payload.format == "docx":
        cached_path = _get_temp_docx_path(payload.file_id)
        if cached_path is not None:
            try:
                docx_bytes = _apply_replacements_to_docx(cached_path, payload.replacements)
            except Exception as exc:
                raise HTTPException(
                    status_code=500, detail=f"原地更新 Word 文档失败：{exc}"
                ) from exc
            download_name = f"{safe_base}_已修订.docx"
        else:
            if not payload.text.strip():
                raise HTTPException(status_code=400, detail="没有可导出的正文内容。")
            docx_bytes = _create_clean_docx_from_text(payload.text)
            download_name = f"{safe_base}.docx"

        return StreamingResponse(
            io.BytesIO(docx_bytes),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": _build_content_disposition(download_name)},
        )

    if not payload.text.strip():
        raise HTTPException(status_code=400, detail="没有可导出的正文内容。")

    if payload.format == "md":
        md_bytes = payload.text.encode("utf-8")
        download_name = f"{safe_base}.md"
        return StreamingResponse(
            io.BytesIO(md_bytes),
            media_type="text/markdown; charset=utf-8",
            headers={"Content-Disposition": _build_content_disposition(download_name)},
        )

    # txt 格式
    txt_bytes = payload.text.encode("utf-8")
    download_name = f"{safe_base}.txt"
    return StreamingResponse(
        io.BytesIO(txt_bytes),
        media_type="text/plain; charset=utf-8",
        headers={"Content-Disposition": _build_content_disposition(download_name)},
    )


@app.post("/api/export-annotated")
async def export_annotated_docx(payload: ExportAnnotatedRequest) -> StreamingResponse:
    """导出带原生 Word 批注（Comments）的审稿版 .docx 文档。"""
    _cleanup_temp_uploads()

    cached_path = _get_temp_docx_path(payload.file_id)
    if cached_path is None:
        raise HTTPException(
            status_code=404,
            detail="原 Word 缓存文件不存在或已过期，请重新上传该 .docx 质检后再导出批注版。",
        )

    try:
        annotated_bytes = create_annotated_docx(
            cached_path,
            payload.issues,
            max_comments=payload.max_comments,
        )
    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"生成原生 Word 批注版失败：{exc}",
        ) from exc

    base_name = Path(payload.filename).stem if payload.filename else "质检文档"
    safe_base = re.sub(r'[\\/:*?"<>|]+', "_", base_name).strip() or "质检文档"
    download_name = f"{safe_base}_批注审稿版.docx"

    return StreamingResponse(
        io.BytesIO(annotated_bytes),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": _build_content_disposition(download_name)},
    )


if __name__ == "__main__":
    uvicorn.run("main:app", host="127.0.0.1", port=8000, reload=True)
