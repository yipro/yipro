"""程序入口：读取 input.pdf 并生成 output.docx。"""

from __future__ import annotations

from pdf_reader import PDFReaderError, read_pdf
from word_writer import WordWriterError, write_docx


def main() -> int:
    input_pdf = "input.pdf"
    output_docx = "output.docx"

    try:
        pages = read_pdf(input_pdf)
        layout = write_docx(pages, output_docx)

        print(f"转换完成：{input_pdf} -> {output_docx}")
        print(
            f"PDF 页面尺寸（首页）: {layout.pdf_width_pt:.2f}pt x {layout.pdf_height_pt:.2f}pt"
        )
        print(
            f"Word 页面尺寸: {layout.word_width_pt:.2f}pt x {layout.word_height_pt:.2f}pt"
        )
        print(
            "Word 页边距: "
            f"top={layout.margin_top_cm:.2f}cm, "
            f"bottom={layout.margin_bottom_cm:.2f}cm, "
            f"left={layout.margin_left_cm:.2f}cm, "
            f"right={layout.margin_right_cm:.2f}cm"
        )
        return 0
    except PDFReaderError as exc:
        print(f"[PDF 提取失败] {exc}")
        return 1
    except WordWriterError as exc:
        print(f"[Word 生成失败] {exc}")
        return 1
    except Exception as exc:
        print(f"[未知错误] {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
