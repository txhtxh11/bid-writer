#!/usr/bin/env python3
"""DOCX结构化提取：提取文档结构和内容，用于历史标书索引。"""
import sys
import os
import json

def extract_docx_structure(docx_path: str) -> dict:
    """提取DOCX结构化信息：标题层级、段落、表格、图片。"""
    try:
        from docx import Document
    except ImportError:
        return {"error": "请安装 python-docx"}
    doc = Document(docx_path)
    result = {
        "filename": os.path.basename(docx_path),
        "title": "",
        "sections": [],
        "tables_count": 0,
        "paragraphs_count": 0,
        "images_count": 0,
        "full_text": ""
    }
    current_section = None
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        result["paragraphs_count"] += 1
        result["full_text"] += text + "\n"
        if para.style.name.startswith("Heading"):
            level_str = para.style.name.replace("Heading ", "")
            try:
                level = int(level_str)
            except ValueError:
                level = 1
            section = {"level": level, "title": text, "content": ""}
            result["sections"].append(section)
            current_section = section
            if level == 1 and not result["title"]:
                result["title"] = text
        elif current_section:
            current_section["content"] += text + "\n"
    result["tables_count"] = len(doc.tables)
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            result["images_count"] += 1
    return result


def extract_key_sections(docx_path: str) -> dict:
    """提取投标书关键章节并按类别归类。"""
    keywords = {
        "公司介绍": ["公司", "概况", "简介", "资质", "荣誉"],
        "技术方案": ["技术", "方案", "架构", "系统", "平台"],
        "实施方案": ["实施", "部署", "进度", "组织", "管理"],
        "售后服务": ["售后", "服务", "运维", "保障", "响应"],
        "人员资质": ["人员", "团队", "证书", "项目经理"],
        "项目经验": ["案例", "业绩", "项目", "合同"],
        "培训方案": ["培训", "教学", "学习"],
        "应急预案": ["应急", "预案", "风险", "安全", "故障"],
    }
    structure = extract_docx_structure(docx_path)
    categorized = {}
    for category, kws in keywords.items():
        categorized[category] = []
        for section in structure.get("sections", []):
            title_lower = section["title"].lower() + section["content"].lower()[:200]
            if any(kw in title_lower for kw in kws):
                categorized[category].append({
                    "title": section["title"],
                    "content": section["content"][:2000]
                })
    return categorized


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python docx_extract.py <docx_path> [--sections]")
        sys.exit(1)
    docx_path = sys.argv[1]
    if not os.path.exists(docx_path):
        print(f"文件不存在: {docx_path}")
        sys.exit(1)
    if "--sections" in sys.argv:
        result = extract_key_sections(docx_path)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        result = extract_docx_structure(docx_path)
        full_text = result.pop("full_text", "")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        print(f"\n[全文长度: {len(full_text)} 字符]")
