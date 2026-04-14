"""PDF 读取模块：提取页面中的文本块、图片和基础版面信息。"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Any

import fitz  # pymupdf


@dataclass
class ExtractedItem:
    """统一的抽取结果项。"""

    kind: str  # "text" | "image"
    page_number: int
    bbox: tuple[float, float, float, float]
    content: str | None = None
    image_bytes: bytes | None = None
    image_ext: str | None = None
    font_size: float | None = None


@dataclass
class PageContent:
    """单页抽取内容与基础版面信息。"""

    page_number: int
    width: float
    height: float
    items: list[ExtractedItem]


class PDFReaderError(RuntimeError):
    """PDF 读取异常。"""


def _extract_text_from_block(block: dict[str, Any]) -> tuple[str, float | None]:
    """将 text block 中的行和 span 合并为自然段文本，并估算平均字号。"""
    lines: list[str] = []
    font_sizes: list[float] = []

    for line in block.get("lines", []):
        spans = line.get("spans", [])
        text_line = "".join(span.get("text", "") for span in spans).strip()
        if text_line:
            lines.append(text_line)

        for span in spans:
            size = span.get("size")
            if isinstance(size, (int, float)):
                font_sizes.append(float(size))

    text = "\n".join(lines).strip()
    if not font_sizes:
        return text, None

    avg_size = sum(font_sizes) / len(font_sizes)
    return text, avg_size


def _extract_image_bytes(doc: fitz.Document, block: dict[str, Any]) -> tuple[bytes, str] | None:
    """从 image block 中提取图片二进制数据。"""
    xref = block.get("xref")
    if not xref:
        return None

    try:
        image_info = doc.extract_image(xref)
        img_bytes = image_info.get("image")
        img_ext = image_info.get("ext", "png")
        if img_bytes:
            return img_bytes, img_ext
        return None
    except Exception:
        return None


def _normalize_repeat_text(text: str) -> str:
    """用于跨页重复检测的标准化文本。"""
    one_line = " ".join(text.split())
    one_line = re.sub(r"\s+", " ", one_line).strip().lower()
    # 将页码数字归一，减少“第 1 页/第 2 页”这种微小差异影响
    one_line = re.sub(r"\d+", "#", one_line)
    return one_line


def _position_zone(item: ExtractedItem, page_height: float) -> tuple[str, int] | None:
    """返回 text block 所在区域（top/bottom）与粗粒度位置桶。"""
    if item.kind != "text" or not item.content:
        return None

    y0, y1 = item.bbox[1], item.bbox[3]
    top_limit = page_height * 0.15
    bottom_limit = page_height * 0.85

    if y1 <= top_limit:
        return "top", int(y0 // 8)
    if y0 >= bottom_limit:
        return "bottom", int(y0 // 8)
    return None


def _detect_header_footer_candidates(pages: list[PageContent]) -> set[tuple[str, str, int]]:
    """识别跨页重复的页眉页脚候选。

    返回键：(zone, normalized_text, y_bucket)
    """
    page_count = len(pages)
    if page_count < 2:
        return set()

    # 至少在 2 页重复；页数较多时提高阈值，降低误删标题风险。
    min_repeat_pages = max(2, math.ceil(page_count * 0.4))

    occurrences: dict[tuple[str, str, int], set[int]] = {}
    sample_text: dict[tuple[str, str, int], str] = {}

    for page in pages:
        for item in page.items:
            zone_info = _position_zone(item, page.height)
            if zone_info is None:
                continue

            zone, y_bucket = zone_info
            text = (item.content or "").strip()
            if not text:
                continue

            # 保护正文标题：过长文本不做页眉页脚候选
            if len(text) > 80:
                continue

            normalized = _normalize_repeat_text(text)
            if len(normalized) < 3:
                continue

            key = (zone, normalized, y_bucket)
            occurrences.setdefault(key, set()).add(page.page_number)
            sample_text.setdefault(key, text)

    candidates: set[tuple[str, str, int]] = set()
    for key, pages_set in occurrences.items():
        if len(pages_set) >= min_repeat_pages:
            candidates.add(key)
            zone, _, y_bucket = key
            pages_sorted = sorted(pages_set)
            print(
                "[页眉页脚剔除候选] "
                f"zone={zone}, y_bucket={y_bucket}, "
                f"text='{sample_text[key]}', pages={pages_sorted}"
            )

    return candidates


def _filter_header_footer(pages: list[PageContent]) -> list[PageContent]:
    """过滤识别出的重复页眉页脚文本块。"""
    candidates = _detect_header_footer_candidates(pages)
    if not candidates:
        return pages

    filtered_pages: list[PageContent] = []
    for page in pages:
        new_items: list[ExtractedItem] = []
        for item in page.items:
            zone_info = _position_zone(item, page.height)
            if zone_info and item.kind == "text" and item.content:
                zone, y_bucket = zone_info
                normalized = _normalize_repeat_text(item.content)
                key = (zone, normalized, y_bucket)
                if key in candidates:
                    print(
                        "[页眉页脚已剔除] "
                        f"page={page.page_number}, zone={zone}, text='{item.content.strip()}'"
                    )
                    continue
            new_items.append(item)

        filtered_pages.append(
            PageContent(
                page_number=page.page_number,
                width=page.width,
                height=page.height,
                items=new_items,
            )
        )

    return filtered_pages


def read_pdf(pdf_path: str) -> list[PageContent]:
    """读取 PDF 并抽取文本、图片和基础版面信息。

    返回值中的 items 已按阅读顺序（优先按 y，再按 x）进行排序。
    """
    try:
        doc = fitz.open(pdf_path)
    except Exception as exc:
        raise PDFReaderError(f"无法打开 PDF 文件：{pdf_path}，错误：{exc}") from exc

    pages: list[PageContent] = []

    try:
        for page_index in range(len(doc)):
            page = doc[page_index]
            page_dict = page.get_text("dict")
            rect = page.rect

            items: list[ExtractedItem] = []
            blocks = page_dict.get("blocks", [])

            for block in blocks:
                bbox_raw = block.get("bbox", (0.0, 0.0, 0.0, 0.0))
                bbox = tuple(float(v) for v in bbox_raw)
                block_type = block.get("type")

                # type 0: text, type 1: image
                if block_type == 0:
                    text, font_size = _extract_text_from_block(block)
                    if text:
                        items.append(
                            ExtractedItem(
                                kind="text",
                                page_number=page_index + 1,
                                bbox=bbox,
                                content=text,
                                font_size=font_size,
                            )
                        )
                elif block_type == 1:
                    extracted = _extract_image_bytes(doc, block)
                    if extracted is None:
                        continue
                    image_bytes, image_ext = extracted
                    items.append(
                        ExtractedItem(
                            kind="image",
                            page_number=page_index + 1,
                            bbox=bbox,
                            image_bytes=image_bytes,
                            image_ext=image_ext,
                        )
                    )

            # 按上到下、左到右排序，尽量贴近阅读顺序
            items.sort(key=lambda it: (it.bbox[1], it.bbox[0]))

            pages.append(
                PageContent(
                    page_number=page_index + 1,
                    width=float(rect.width),
                    height=float(rect.height),
                    items=items,
                )
            )

        # 识别并过滤跨页重复页眉页脚文本
        return _filter_header_footer(pages)
    except Exception as exc:
        raise PDFReaderError(f"提取 PDF 内容失败：{exc}") from exc
    finally:
        doc.close()
