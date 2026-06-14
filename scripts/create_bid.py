#!/usr/bin/env python3
"""投标书DOCX生成：根据结构化内容生成格式规范的投标书。"""
import sys
import os

try:
    from docx import Document
    from docx.shared import Pt, Inches, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
except ImportError:
    print("请安装 python-docx: pip install python-docx")
    sys.exit(1)


def create_bid_document(output_path: str, sections: dict, metadata: dict = None):
    """生成投标书DOCX。
    sections = {
        "title": "title",
        "chapters": [{"title": "...", "content": "...", "tables": [...]}]
    }
    """
    doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.name = '宋体'
    font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 封面
    for _ in range(6):
        doc.add_paragraph()
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(sections.get("title", "投标文件"))
    title_run.font.size = Pt(22)
    title_run.font.bold = True
    title_run.font.name = '黑体'
    title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    doc.add_paragraph()
    if metadata:
        for key in ["项目名称", "项目编号", "投标人", "日期"]:
            if key in metadata:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(f"{key}：{metadata[key]}")
                r.font.size = Pt(14)
    doc.add_page_break()

    # 目录占位
    toc_title = doc.add_paragraph()
    toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    toc_run = toc_title.add_run("目  录")
    toc_run.font.size = Pt(16)
    toc_run.font.bold = True
    toc_run.font.name = '黑体'
    toc_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    doc.add_paragraph("（目录将在Word中右键更新域以自动生成）")
    doc.add_page_break()

    # 章节
    for chapter in sections.get("chapters", []):
        ch_title = doc.add_heading(chapter["title"], level=1)
        for run in ch_title.runs:
            run.font.name = '黑体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        content = chapter.get("content", "")
        for line in content.split("\n"):
            line = line.strip()
            if not line:
                continue
            if line.startswith("## "):
                h2 = doc.add_heading(line[3:], level=2)
                for run in h2.runs:
                    run.font.name = '黑体'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
            elif line.startswith("### "):
                h3 = doc.add_heading(line[4:], level=3)
                for run in h3.runs:
                    run.font.name = '黑体'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
            elif line.startswith("- ") or line.startswith("* "):
                doc.add_paragraph(line[2:], style='List Bullet')
            elif line.startswith(("1. ", "2. ", "3. ")):
                dot_pos = line.index(". ")
                doc.add_paragraph(line[dot_pos+2:], style='List Number')
            else:
                p = doc.add_paragraph(line)
                p.paragraph_format.first_line_indent = Pt(24)
        for table_data in chapter.get("tables", []):
            headers = table_data.get("headers", [])
            rows = table_data.get("rows", [])
            if not headers:
                continue
            table = doc.add_table(rows=1 + len(rows), cols=len(headers))
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for j, header in enumerate(headers):
                cell = table.rows[0].cells[j]
                cell.text = header
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.font.bold = True
                        run.font.size = Pt(10)
            for i, row in enumerate(rows):
                for j, val in enumerate(row):
                    if j < len(headers):
                        cell = table.rows[i + 1].cells[j]
                        cell.text = str(val)
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.font.size = Pt(10)
            doc.add_paragraph()

    # 盖章页
    doc.add_page_break()
    for _ in range(8):
        doc.add_paragraph()
    seal_title = doc.add_paragraph()
    seal_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    seal_run = seal_title.add_run("（此页为盖章页，请盖章后扫描）")
    seal_run.font.size = Pt(14)
    seal_run.font.bold = True
    doc.add_paragraph()
    for item in [
        "投标人名称（盖章）：______________________",
        "法定代表人或授权代表（签字）：______________________",
        "日期：____年____月____日"
    ]:
        p = doc.add_paragraph(item)
        p.paragraph_format.space_before = Pt(20)

    doc.save(output_path)
    print(f"投标书已生成: {output_path}")
    return output_path


if __name__ == "__main__":
    sample = {
        "title": "XX项目投标文件",
        "chapters": [
            {
                "title": "第一章 项目概述",
                "content": "## 1.1 项目背景\n本项目旨在...\n\n## 1.2 建设目标\n- 目标一\n- 目标二",
            },
        ]
    }
    output = sys.argv[1] if len(sys.argv) > 1 else "投标书_sample.docx"
    create_bid_document(output, sample, metadata={
        "项目名称": "XX项目",
        "项目编号": "XXXX-2026-001",
        "投标人": "XX科技有限公司",
        "日期": "2026年  月  日"
    })
