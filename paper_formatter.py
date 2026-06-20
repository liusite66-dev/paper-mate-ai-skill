#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
学术论文排版工具
"""

import re
import sys
import io

if sys.platform == 'win32':
    import os
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    os.environ['PYTHONLEGACYWINDOWSSTDIO'] = 'utf-8'
    sys.stdin = io.TextIOWrapper(sys.stdin.buffer, encoding='utf-8')
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


AI_PROMPT_TEMPLATE = """请帮我把以下论文内容转换成Markdown格式，并严格按照'摘要'、'关键词'、'正文'、'参考文献'四个板块输出"""

# 脚注存储
_footnote_storage = []


def create_footnote_styles(doc):
    """创建脚注相关样式"""
    styles = doc.styles
    try:
        fn_ref_style = styles['Footnote Reference']
    except KeyError:
        fn_ref_style = styles.add_style('Footnote Reference', 2)
        fn_ref_style.base_style = None
        fn_ref_style.font.size = Pt(9)
        fn_ref_style.font.name = 'Times New Roman'
        fn_ref_style.font.superscript = True

    try:
        fn_text_style = styles['Footnote Text']
    except KeyError:
        fn_text_style = styles.add_style('Footnote Text', 1)
        fn_text_style.base_style = None
        fn_text_style.font.size = Pt(9)
        fn_text_style.font.name = 'Times New Roman'
        fn_text_style.paragraph_format.space_before = Pt(0)
        fn_text_style.paragraph_format.space_after = Pt(0)


def reset_footnotes():
    global _footnote_storage
    _footnote_storage = []


def set_font(run, font_name_cn="宋体", font_name_en="Times New Roman", size=12):
    run.font.size = Pt(size)
    run.font.name = font_name_en
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), font_name_cn)
    rFonts.set(qn('w:hAnsi'), font_name_cn)


def set_page_margins(section):
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)


def set_footnote_num_format(section):
    """设置脚注编号格式为阿拉伯数字（非圆圈等特殊格式）"""
    sectPr = section._sectPr
    footnotePr = sectPr.find(qn('w:footnotePr'))
    if footnotePr is None:
        footnotePr = OxmlElement('w:footnotePr')
        sectPr.append(footnotePr)
    numFmt = footnotePr.find(qn('w:numFmt'))
    if numFmt is None:
        numFmt = OxmlElement('w:numFmt')
        footnotePr.append(numFmt)
    numFmt.set(qn('w:val'), 'decimal')


def add_section_header(section, title):
    header = section.header
    header.is_linked_to_previous = False
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p.clear()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    set_font(run, size=10.5)


def add_section_footer(section):
    """设置页脚 - 页码从1开始"""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.clear()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Run 1: begin
    run1 = p.add_run()
    fldChar_begin = OxmlElement('w:fldChar')
    fldChar_begin.set(qn('w:fldCharType'), 'begin')
    run1._r.append(fldChar_begin)

    # Run 2: instrText
    run2 = p.add_run()
    instrText = OxmlElement('w:instrText')
    instrText.text = ' PAGE '
    run2._r.append(instrText)

    # Run 3: separate
    run3 = p.add_run()
    fldChar_sep = OxmlElement('w:fldChar')
    fldChar_sep.set(qn('w:fldCharType'), 'separate')
    run3._r.append(fldChar_sep)

    # Run 4: display text
    run4 = p.add_run("1")
    run4.font.size = Pt(10.5)
    run4.font.name = 'Times New Roman'
    rPr4 = run4._r.get_or_add_rPr()
    rFonts4 = rPr4.get_or_add_rFonts()
    rFonts4.set(qn('w:eastAsia'), '宋体')

    # Run 5: end
    run5 = p.add_run()
    fldChar_end = OxmlElement('w:fldChar')
    fldChar_end.set(qn('w:fldCharType'), 'end')
    run5._r.append(fldChar_end)


def add_footnote_reference_to_paragraph(paragraph, footnote_num):
    """向段落添加脚注引用"""
    run = paragraph.add_run()
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.font.superscript = True

    r = run._element
    rPr = r.get_or_add_rPr()

    rStyle = OxmlElement('w:rStyle')
    rStyle.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', 'FootnoteReference')
    rPr.append(rStyle)

    footnoteReference = OxmlElement('w:footnoteReference')
    footnoteReference.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id', str(footnote_num))
    r.append(footnoteReference)


def process_text_with_footnotes(doc, text):
    global _footnote_storage

    pattern = r'\[([^\]]+)\]'
    all_footnote_matches = re.findall(pattern, text)
    parts = re.split(pattern, text)

    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Pt(21)
    paragraph.paragraph_format.line_spacing = Pt(20)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    footnote_cache = {}
    current_id = len(_footnote_storage) + 1

    for part in parts:
        if part in footnote_cache:
            add_footnote_reference_to_paragraph(paragraph, footnote_cache[part])
        elif part in all_footnote_matches:
            footnote_cache[part] = current_id
            _footnote_storage.append(part)
            add_footnote_reference_to_paragraph(paragraph, current_id)
            current_id += 1
        else:
            if part.strip():
                process_inline_formats(paragraph, part)

    return paragraph


def process_inline_formats(paragraph, text):
    parts = []
    last_end = 0

    for match in re.finditer(r'\*\*(.+?)\*\*|\*(.+?)\*', text):
        if match.start() > last_end:
            parts.append(('text', text[last_end:match.start()]))

        if match.group(1):
            parts.append(('bold', match.group(1)))
        else:
            parts.append(('italic', match.group(2)))

        last_end = match.end()

    if last_end < len(text):
        parts.append(('text', text[last_end:]))

    if not parts:
        parts = [('text', text)]

    for part_type, part_content in parts:
        run = paragraph.add_run(part_content)
        set_font(run, font_name_cn='宋体', font_name_en='Times New Roman', size=12)
        if part_type == 'bold':
            run.bold = True
        elif part_type == 'italic':
            run.italic = True


def add_h1_heading(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(18)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(16)
    run.bold = True
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), '黑体')
    rFonts.set(qn('w:hAnsi'), '黑体')
    return p


def add_h2_heading(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    # 左缩进 2 汉字字符
    pPr = p._element.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    ind.set(qn('w:leftChars'), '200')
    ind.set(qn('w:firstLine'), '0')
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(14)
    run.bold = True
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), '黑体')
    rFonts.set(qn('w:hAnsi'), '黑体')
    return p


def add_h3_heading(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    # 左缩进 2 汉字字符
    pPr = p._element.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    ind.set(qn('w:leftChars'), '200')
    ind.set(qn('w:firstLine'), '0')
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(13)
    run.bold = False
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), '黑体')
    rFonts.set(qn('w:hAnsi'), '黑体')
    return p


def add_h4_heading(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    # 左缩进 2 汉字字符
    pPr = p._element.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    ind.set(qn('w:leftChars'), '200')
    ind.set(qn('w:firstLine'), '0')
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)
    run.bold = False
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), '黑体')
    rFonts.set(qn('w:hAnsi'), '黑体')
    return p


def add_list_item(doc, text, is_ordered=False, number=None):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(21)
    p.paragraph_format.line_spacing = Pt(20)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.left_indent = Cm(1)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    if is_ordered and number:
        prefix = f"{number}."
        run = p.add_run(prefix + " " + text)
    else:
        run = p.add_run("• " + text)

    set_font(run, font_name_cn='宋体', font_name_en='Times New Roman', size=12)
    return p


def add_markdown_line(doc, md_line):
    h1_match = re.match(r'^#\s+(.+)$', md_line)
    h2_match = re.match(r'^##\s+(.+)$', md_line)
    h3_match = re.match(r'^###\s+(.+)$', md_line)
    h4_match = re.match(r'^####\s+(.+)$', md_line)

    if h1_match:
        return add_h1_heading(doc, h1_match.group(1))
    if h2_match:
        return add_h2_heading(doc, h2_match.group(1))
    if h3_match:
        return add_h3_heading(doc, h3_match.group(1))
    if h4_match:
        return add_h4_heading(doc, h4_match.group(1))

    list_match = re.match(r'^[-*]\s+(.+)$', md_line)
    if list_match:
        return add_list_item(doc, list_match.group(1), is_ordered=False)

    ordered_match = re.match(r'^(\d+)\.\s+(.+)$', md_line)
    if ordered_match:
        num = int(ordered_match.group(1))
        return add_list_item(doc, ordered_match.group(2), is_ordered=True, number=num)

    return process_text_with_footnotes(doc, md_line)


def add_markdown_content(doc, md_text):
    lines = md_text.strip().split('\n')

    for line in lines:
        stripped = line.strip()

        if not stripped:
            continue

        add_markdown_line(doc, stripped)


def add_references(doc, ref_text):
    lines = ref_text.strip().split('\n')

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

    for line in lines:
        if line.strip():
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = Pt(20)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.left_indent = Cm(0.74)
            p.paragraph_format.first_line_indent = Cm(-0.74)
            run = p.add_run(line.strip())
            set_font(run, font_name_cn='宋体', font_name_en='Times New Roman', size=12)
        else:
            continue

    return doc


def create_footnotes_part(doc):
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI

    footnotes_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:footnote w:type="separator" w:id="-1">
<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>
<w:r><w:separator/></w:r>
</w:footnote>
<w:footnote w:type="continuationSeparator" w:id="0">
<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>
<w:r><w:continuationSeparator/></w:r>
</w:footnote>
</w:footnotes>'''

    footnotes_part = Part(
        PackURI('/word/footnotes.xml'),
        'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        footnotes_xml.encode('utf-8')
    )

    doc.part.relate_to(
        footnotes_part,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'
    )

    return footnotes_part


def add_footnotes_to_document(doc, footnotes_list):
    """将脚注添加到文档"""
    if not footnotes_list:
        return

    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    from lxml import etree

    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # 创建完整的脚注XML
    footnotes_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="{W}">
<w:footnote w:type="separator" w:id="-1">
<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p>
</w:footnote>
<w:footnote w:type="continuationSeparator" w:id="0">
<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p>
</w:footnote>
</w:footnotes>'''

    footnotes_tree = etree.fromstring(footnotes_xml.encode('utf-8'))

    # 添加每个脚注
    for i, fn_text in enumerate(footnotes_list):
        fn_id = i + 1

        # 创建脚注元素
        footnote_elem = etree.SubElement(footnotes_tree, f'{{{W}}}footnote')
        footnote_elem.set(f'{{{W}}}id', str(fn_id))
        footnote_elem.set(f'{{{W}}}type', 'normal')

        # 脚注段落
        p_elem = etree.SubElement(footnote_elem, f'{{{W}}}p')

        # 段落属性
        pPr = etree.SubElement(p_elem, f'{{{W}}}pPr')
        pStyle = etree.SubElement(pPr, f'{{{W}}}pStyle')
        pStyle.set(f'{{{W}}}val', 'FootnoteText')

        # 脚注引用run（页脚区域不上标）
        r1 = etree.SubElement(p_elem, f'{{{W}}}r')
        rPr1 = etree.SubElement(r1, f'{{{W}}}rPr')
        rFonts1 = etree.SubElement(rPr1, f'{{{W}}}rFonts')
        rFonts1.set(f'{{{W}}}ascii', 'Times New Roman')
        rFonts1.set(f'{{{W}}}hAnsi', 'Times New Roman')
        sz1 = etree.SubElement(rPr1, f'{{{W}}}sz')
        sz1.set(f'{{{W}}}val', '18')
        footnoteRef = etree.SubElement(r1, f'{{{W}}}footnoteRef')

        # 脚注内容run
        r2 = etree.SubElement(p_elem, f'{{{W}}}r')
        t = etree.SubElement(r2, f'{{{W}}}t')
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = ' ' + fn_text

    # 创建脚注部分
    footnotes_xml_final = etree.tostring(footnotes_tree, xml_declaration=True, encoding='UTF-8', standalone=True)

    footnotes_part = Part(
        PackURI('/word/footnotes.xml'),
        'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        footnotes_xml_final
    )

    doc.part.relate_to(
        footnotes_part,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'
    )


def read_multiline_input(prompt, end_marker="END"):
    print(f"\n{prompt}")
    print(f"(输入完成后，在单独一行输入 '{end_marker}' 结束)")

    lines = []
    while True:
        try:
            line = input()
            if line.strip() == end_marker:
                break
            lines.append(line)
        except EOFError:
            break

    return '\n'.join(lines)


def main():
    global _footnote_storage
    reset_footnotes()

    print("\n" + "=" * 60)
    print("        学术论文排版工具")
    print("=" * 60)

    print("\n请按提示依次输入论文的各个部分内容（可直接回车跳过）。\n")

    abstract = read_multiline_input("【第1部分】请输入摘要内容（直接回车跳过）：")
    print("\n【第2部分】请输入关键词（用逗号或空格分隔，直接回车跳过）：")
    keywords = input().strip()
    body = read_multiline_input("【第3部分】请输入正文内容（Markdown格式，直接回车跳过）：")
    references = read_multiline_input("【第4部分】请输入参考文献（直接回车跳过）：")

    if not any([abstract.strip(), keywords.strip(), body.strip(), references.strip()]):
        print("\n未输入任何内容，程序退出。")
        return

    doc = Document()

    abstract = abstract.strip()
    keywords = keywords.strip()
    body = body.strip()
    references = references.strip()

    has_abstract = bool(abstract or keywords)
    has_body = bool(body)
    has_references = bool(references)

    if has_abstract:
        section = doc.sections[0]
        set_page_margins(section)
        add_section_footer(section)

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

        if abstract:
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(21)
            p.paragraph_format.line_spacing = Pt(20)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(abstract)
            set_font(run, size=12)

        if keywords:
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = Pt(20)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run("关键词：")
            set_font(run, size=12)
            run.bold = True
            keywords_line = keywords.replace(',', '；').replace('，', '；').replace(' ', '；')
            run2 = p.add_run(keywords_line)
            set_font(run2, size=12)

    if has_body:
        if has_abstract:
            doc.add_section()

        body_section = doc.sections[-1]
        set_page_margins(body_section)

        first_title = "正文"
        body_lines = body.strip().split('\n')
        for line in body_lines:
            match = re.match(r'^#\s+(.+)$', line.strip())
            if match:
                first_title = match.group(1)
                break

        add_section_footer(body_section)

        add_markdown_content(doc, body)

    if has_references:
        if has_abstract or has_body:
            doc.add_section()

        ref_section = doc.sections[-1]
        set_page_margins(ref_section)
        add_section_footer(ref_section)

        add_references(doc, references)

    # 设置脚注编号格式为阿拉伯数字 & 确保页码从1开始连续编排
    for i, section in enumerate(doc.sections):
        set_footnote_num_format(section)
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn('w:pgNumType'))
        if pgNumType is not None:
            sectPr.remove(pgNumType)
        if i == 0:
            pgNumType = OxmlElement('w:pgNumType')
            pgNumType.set(qn('w:start'), '1')
            sectPr.append(pgNumType)

    if _footnote_storage:
        create_footnote_styles(doc)
        add_footnotes_to_document(doc, _footnote_storage)

    import os
    output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test")
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, "output.docx")
    doc.save(output_path)

    print(f"\n{'=' * 60}")
    print(f"排版完成！已生成 {output_path}")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
