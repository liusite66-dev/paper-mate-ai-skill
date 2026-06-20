#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PaperMate MCP Server
让 Claude 等 AI 模型具备论文排版能力，直接输出符合
中国政法大学硕博论文规范的 Word 文档。

安装后，Claude 可以直接调用 format_paper 工具排版论文。

依赖：pip install python-docx lxml mcp
"""

import sys, os, io
if sys.platform == 'win32':
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    os.environ['PYTHONLEGACYWINDOWSSTDIO'] = 'utf-8'
    sys.stdin = io.TextIOWrapper(sys.stdin.buffer, encoding='utf-8')
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

from mcp.server.fastmcp import FastMCP

# 复用 paper_formatter 的核心排版逻辑
from paper_formatter import (
    reset_footnotes, create_footnote_styles,
    set_font, set_page_margins, set_footnote_num_format,
    add_markdown_line, add_footnotes_to_document
)
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

mcp = FastMCP("PaperMate")


def build_docx(body: str, abstract: str = "", keywords: str = "",
               references: str = "", output: str = "output.docx") -> str:
    """排版引擎"""
    reset_footnotes()
    import paper_formatter as pf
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

    if pf._footnote_storage:
        create_footnote_styles(doc)
        add_footnotes_to_document(doc, pf._footnote_storage)

    doc.save(output)
    return output


# ── MCP Tools ──

@mcp.tool()
def format_paper(
    body: str,
    abstract: str = "",
    keywords: str = "",
    references: str = "",
    output_path: str = "output.docx"
) -> str:
    """将 Markdown 格式论文排版为法大规范 Word 文档。正文用 #~#### 表示1~4级标题，[文字] 表示脚注，**文字** 表示加粗。"""
    return build_docx(body, abstract, keywords, references, output_path)


@mcp.tool()
def get_format_spec() -> str:
    """获取中国政法大学硕博论文完整排版规范速查表"""
    return """
中国政法大学硕博论文排版规范

页边距：上下左右 2.54cm
正文：宋体 / Times New Roman 12pt，20pt固定行距，首行缩进2字符，两端对齐

一级标题 | 黑体 16pt 加粗 居中 | 段前24pt 段后18pt | 单倍行距
二级标题 | 黑体 14pt 加粗 左对齐 | 左缩进2字符 | 段前24pt 段后6pt
三级标题 | 黑体 13pt 不加粗 左对齐 | 左缩进2字符 | 段前12pt 段后6pt
四级标题 | 黑体 12pt 不加粗 左对齐 | 左缩进2字符 | 段前12pt 段后6pt

脚注引用 | Times New Roman 9pt 上标
脚注正文 | 宋体 9pt 页脚区域 正常显示 阿拉伯数字编号
参考文献标题 | 黑体 18pt 加粗 居中 | 段前24pt 段后18pt
参考文献内容 | 宋体 12pt 悬挂缩进0.74cm | 20pt固定行距

Markdown: # → 一级  ## → 二级  ### → 三级  #### → 四级  [ ] → 脚注  ** ** → 加粗
"""


if __name__ == '__main__':
    mcp.run()
