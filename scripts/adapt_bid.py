#!/usr/bin/env python3
"""
投标书适配器：直接在旧投标书DOCX上修改，保留全部格式。
根据招标分析结果，执行精准的文本替换。
"""
import sys
import os
import json
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

def analyze_old_bid(docx_path: str) -> dict:
    """分析旧投标书的结构和元数据。"""
    doc = Document(docx_path)
    info = {
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "sections": len(doc.sections),
        "images": 0,
        "styles": set(),
        "text_sample": "",
    }
    for p in doc.paragraphs[:100]:
        t = p.text.strip()
        if t:
            info["styles"].add(p.style.name)
            info["text_sample"] += t[:100] + "\n"
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            info["images"] += 1
    info["styles"] = sorted(info["styles"])
    return info

def find_and_replace_in_paragraphs(doc, replacements: dict):
    """
    在文档所有段落中执行查找替换。
    replacements = {旧文本: 新文本}
    保留原有的run格式（字体、大小、颜色等）。
    """
    changes = 0
    for para in doc.paragraphs:
        for run in para.runs:
            for old_text, new_text in replacements.items():
                if old_text in run.text:
                    run.text = run.text.replace(old_text, new_text)
                    changes += 1
    
    # 也处理表格中的文本
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        for old_text, new_text in replacements.items():
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, new_text)
                                changes += 1
    return changes

def find_and_replace_in_headers_footers(doc, replacements: dict):
    """在页眉页脚中也执行替换。"""
    changes = 0
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            if header:
                for para in header.paragraphs:
                    for run in para.runs:
                        for old_text, new_text in replacements.items():
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, new_text)
                                changes += 1
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            if footer:
                for para in footer.paragraphs:
                    for run in para.runs:
                        for old_text, new_text in replacements.items():
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, new_text)
                                changes += 1
    return changes

def adapt_bid(old_bid_path: str, output_path: str, replacements: dict):
    """
    适配旧投标书：加载→替换→保存。
    
    replacements 示例:
    {
        "旧项目名称": "新项目名称",
        "旧甲方名称": "新甲方名称",
        "旧项目编号": "新项目编号",
        "2026年05月19日": "2026年06月14日",
    }
    """
    print(f"加载旧投标书: {old_bid_path}")
    doc = Document(old_bid_path)
    
    print(f"文档信息: {len(doc.paragraphs)} 段落, {len(doc.tables)} 表格, {len(doc.sections)} 节")
    
    # 执行替换
    para_changes = find_and_replace_in_paragraphs(doc, replacements)
    hf_changes = find_and_replace_in_headers_footers(doc, replacements)
    
    total = para_changes + hf_changes
    print(f"替换完成: {total} 处修改 (段落: {para_changes}, 页眉页脚: {hf_changes})")
    
    # 打印每条替换的详情
    for old, new in replacements.items():
        found = para_changes > 0  # simplified
        print(f"  '{old[:40]}' -> '{new[:40]}'")
    
    # 保存
    doc.save(output_path)
    file_size = os.path.getsize(output_path)
    print(f"\n已保存: {output_path}")
    print(f"文件大小: {file_size} bytes ({file_size/1024:.1f} KB)")
    
    return total

if __name__ == "__main__":
    # 示例：用旧投标书生成新投标书
    # 本例中旧投标书和招标文件是同一项目，所以替换内容较少
    # 但展示了方法：传入旧文件路径 + 替换规则 → 输出新文件
    
    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    old_bid = os.path.join(base, "knowledge", "past_bids", 
                           "应答书-中国银行韶关分行-韶关市外经汽车修理厂2026-5.docx")
    output = os.path.join(base, "output", 
                          "应答书_适配版_中国银行韶关分行_业务用车定点维护服务.docx")
    
    # 替换规则：从旧→新
    # 此处为演示同一项目的适配效果
    REPLACEMENTS = {
        "2026年05月19日": "2026年06月14日",
        "2026年 05 月 19 日": "2026年 06 月 14 日",
        "2026年5月19日": "2026年6月14日",
    }
    
    changes = adapt_bid(old_bid, output, REPLACEMENTS)
    print(f"\n适配完成，共 {changes} 处修改。")
