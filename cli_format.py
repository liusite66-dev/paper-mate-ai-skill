#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PaperMate CLI — 命令行排版工具
所有支持 Shell 执行能力的 AI（Codex、Cursor、Claude Code 等）均可调用。

用法：
  python cli_format.py -i input.md -o output.docx
  python cli_format.py -i input.md -o output.docx --abstract "摘要内容" --keywords "关键词1；关键词2" --references "refs.md"
"""

import argparse
import sys
import io
import os

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from paper_formatter import (
    reset_footnotes, create_footnote_styles,
    set_font, set_page_margins, set_footnote_num_format,
    add_markdown_line, add_footnotes_to_document
)
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def build_docx(body: str, abstract: str = "", keywords: str = "",
               references: str = "", output: str = "output.docx") -> str:
    """核心排版逻辑，供 CLI 和 MCP 共用"""
    reset_footnotes()
    import paper_formatter
    doc = Document()

    has_abstract = bool(abstract.strip() or keywords.strip())
    has_body = bool(body.strip())
    has_references = bool(references.strip())

    if has_abstract:
        section = doc.sections[0]
        set_page_margins(section)
        set_footnote_num_format(section)

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(24)
        p.paragraph_format.space_after = Pt(18)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run("摘  要")
        run.font.name = 'Times New Roman'
        run.font.size = Pt(18)
        run.bold = True
        r = run._element
        rPr = r.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn('w:eastAsia'), '黑体')

        if abstract.strip():
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(21)
            p.paragraph_format.line_spacing = Pt(20)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            run = p.add_run(abstract.strip())
            set_font(run, size=12)

        if keywords.strip():
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = Pt(20)
            run = p.add_run("关键词：")
            set_font(run, size=12)
            run.bold = True
            kw = keywords.replace(',', '；').replace('，', '；').replace(' ', '；')
            run2 = p.add_run(kw)
            set_font(run2, size=12)

    if has_body:
        if has_abstract:
            doc.add_section()
        body_section = doc.sections[-1]
        set_page_margins(body_section)
        set_footnote_num_format(body_section)
        for line in body.strip().split('\n'):
            if line.strip():
                add_markdown_line(doc, line.strip())

    if has_references:
        if has_abstract or has_body:
            doc.add_section()
        ref_section = doc.sections[-1]
        set_page_margins(ref_section)

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(24)
        p.paragraph_format.space_after = Pt(18)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run("参考文献")
        run.font.name = 'Times New Roman'
        run.font.size = Pt(18)
        run.bold = True
        r = run._element
        rPr = r.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn('w:eastAsia'), '黑体')
        rFonts.set(qn('w:hAnsi'), '黑体')

        for line in references.strip().split('\n'):
            if line.strip():
                p = doc.add_paragraph()
                p.paragraph_format.line_spacing = Pt(20)
                p.paragraph_format.left_indent = Cm(0.74)
                p.paragraph_format.first_line_indent = Cm(-0.74)
                run = p.add_run(line.strip())
                set_font(run, font_name_cn='宋体', size=12)

    if paper_formatter._footnote_storage:
        create_footnote_styles(doc)
        add_footnotes_to_document(doc, paper_formatter._footnote_storage)

    doc.save(output)
    return output


def main():
    parser = argparse.ArgumentParser(
        description="PaperMate CLI — 将 Markdown 论文排版为法大规范 Word 文档"
    )
    parser.add_argument("-i", "--input", help="Markdown 正文文件路径")
    parser.add_argument("-o", "--output", default="output.docx", help="输出 Word 文件路径")
    parser.add_argument("--abstract", default="", help="摘要文本")
    parser.add_argument("--keywords", default="", help="关键词（分号分隔）")
    parser.add_argument("--references", default="", help="参考文献文本或文件路径")
    parser.add_argument("--body", default="", help="直接传入正文 Markdown 字符串（与 -i 二选一）")

    args = parser.parse_args()

    # 读取正文
    body = args.body
    if not body and args.input:
        with open(args.input, 'r', encoding='utf-8') as f:
            body = f.read()

    if not body:
        print("请通过 -i 指定输入文件，或 --body 直接传入 Markdown 内容")
        sys.exit(1)

    # 参考文献可能是文件路径
    refs = args.references
    if refs and os.path.isfile(refs):
        with open(refs, 'r', encoding='utf-8') as f:
            refs = f.read()

    output = build_docx(
        body=body,
        abstract=args.abstract,
        keywords=args.keywords,
        references=refs,
        output=args.output
    )
    print(f"排版完成：{output}")


if __name__ == '__main__':
    main()
