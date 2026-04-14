"""Word 写入模块：将提取结果写入 DOCX。"""

from __future__ import annotations

import io
from dataclasses import dataclass

from docx import Document
from docx.shared import Cm, Inches, Pt

from pdf_reader import ExtractedItem, PageContent


class WordWriterError(RuntimeError):
    """Word 写入异常。"""


@dataclass
class LayoutInfo:
    """用于调试输出的页面与页边距信息。"""

    pdf_width_pt: float
    pdf_height_pt: float
    word_width_pt: float
    word_height_pt: float
    margin_top_cm: float
    margin_bottom_cm: float
    margin_left_cm: float
    margin_right_cm: float


def _fit_width_inches(item_bbox: tuple[float, float, float, float], page_width_pt: float) -> float | None:
    """根据 PDF 坐标估算图片在 Word 中的显示宽度。

    PDF 坐标单位是 point（1/72 inch）。这里做保守缩放，避免图片过大。
    """
    x0, _, x1, _ = item_bbox
    item_width_pt = max(1.0, x1 - x0)
    page_width_pt = max(1.0, page_width_pt)

    # 以 6.5 英寸正文宽度为基准进行比例缩放
    base_text_width_inch = 6.5
    width_inch = (item_width_pt / page_width_pt) * base_text_width_inch
    width_inch = min(max(width_inch, 1.0), base_text_width_inch)
    return width_inch


def _can_merge(prev: ExtractedItem, curr: ExtractedItem, page_width: float) -> bool:
    """判断两个文本块是否应合并成同一段落。"""
    if prev.kind != "text" or curr.kind != "text":
        return False

    if not prev.content or not curr.content:
        return False

    # 规则1：纵向距离接近（两块上下衔接）
    vertical_gap = curr.bbox[1] - prev.bbox[3]
    if vertical_gap > 14.0:  # 约一个常见文本行高
        return False

    # 规则2：字号接近（防止标题与正文误合并）
    if prev.font_size and curr.font_size:
        if abs(prev.font_size - curr.font_size) > 1.2:
            return False

    # 规则3：左边界接近，表示阅读连续
    left_delta = abs(curr.bbox[0] - prev.bbox[0])
    if left_delta > page_width * 0.08:
        return False

    return True


def _merge_text_blocks_in_page(page: PageContent) -> list[ExtractedItem]:
    """对同一页阅读顺序连续的近邻文本块做段落级合并。"""
    merged_items: list[ExtractedItem] = []
    pending_text: ExtractedItem | None = None

    for item in page.items:
        if item.kind != "text":
            if pending_text is not None:
                merged_items.append(pending_text)
                pending_text = None
            merged_items.append(item)
            continue

        if pending_text is None:
            pending_text = item
            continue

        if _can_merge(pending_text, item, page.width):
            # 合并文本内容并扩展包围框
            joiner = " "
            if pending_text.content and pending_text.content.rstrip().endswith("-"):
                joiner = ""

            pending_text = ExtractedItem(
                kind="text",
                page_number=item.page_number,
                bbox=(
                    min(pending_text.bbox[0], item.bbox[0]),
                    min(pending_text.bbox[1], item.bbox[1]),
                    max(pending_text.bbox[2], item.bbox[2]),
                    max(pending_text.bbox[3], item.bbox[3]),
                ),
                content=f"{pending_text.content.rstrip()}{joiner}{item.content.lstrip()}",
                font_size=(pending_text.font_size or item.font_size),
            )
        else:
            merged_items.append(pending_text)
            pending_text = item

    if pending_text is not None:
        merged_items.append(pending_text)

    return merged_items


def write_docx(pages: list[PageContent], output_path: str) -> LayoutInfo:
    """写入 DOCX，尽量保持阅读顺序和段落结构。"""
    try:
        doc = Document()

        if not pages:
            doc.save(output_path)
            return LayoutInfo(0.0, 0.0, 0.0, 0.0, 1.5, 1.5, 1.5, 1.5)

        # 仅根据 PDF 首页设置 Word 页面尺寸与页边距
        first_page = pages[0]
        section = doc.sections[0]
        section.page_width = Pt(first_page.width)
        section.page_height = Pt(first_page.height)

        # 统一较小且合理的页边距：1.5cm
        margin = Cm(1.5)
        section.top_margin = margin
        section.bottom_margin = margin
        section.left_margin = margin
        section.right_margin = margin

        for page_idx, page in enumerate(pages):
            # 先做段落级合并，再写入 Word
            merged_items = _merge_text_blocks_in_page(page)
            for item in merged_items:
                if item.kind == "text" and item.content:
                    doc.add_paragraph(item.content.strip())
                elif item.kind == "image" and item.image_bytes:
                    p = doc.add_paragraph()
                    run = p.add_run()
                    width_inch = _fit_width_inches(item.bbox, page.width)
                    run.add_picture(io.BytesIO(item.image_bytes), width=Inches(width_inch))

            # 页面之间插入分页符（最后一页不加）
            if page_idx < len(pages) - 1:
                doc.add_page_break()

        doc.save(output_path)

        return LayoutInfo(
            pdf_width_pt=float(first_page.width),
            pdf_height_pt=float(first_page.height),
            word_width_pt=float(section.page_width.pt),
            word_height_pt=float(section.page_height.pt),
            margin_top_cm=float(section.top_margin.cm),
            margin_bottom_cm=float(section.bottom_margin.cm),
            margin_left_cm=float(section.left_margin.cm),
            margin_right_cm=float(section.right_margin.cm),
        )
    except Exception as exc:
        raise WordWriterError(f"写入 DOCX 失败：{exc}") from exc
