#!/usr/bin/env python3
"""
bid-writer-cli — 投标书工具命令行（脱离 OpenClaw 独立运行）

用法:
  # 1. 分析招标文件
  python bid_cli.py analyze-tender 招标文件.docx
 
  # 2. 分析旧投标书结构
  python bid_cli.py analyze-bid 旧投标书.docx

  # 3. 适配旧投标书（需提供替换规则JSON）
  python bid_cli.py adapt 旧投标书.docx 替换规则.json -o 新投标书.docx

  # 4. 废标检查
  python bid_cli.py check 投标书.docx

  # 5. 从知识库生成（需先有知識模塊）
  python bid_cli.py generate 配置.json -o 输出.docx

替换规则JSON示例 (rules.json):
{
  "replacements": {
    "旧项目名称": "新项目名称",
    "旧甲方公司": "新甲方公司", 
    "BOC-XXX-001": "BOC-YYY-002",
    "2026年05月19日": "2026年06月14日"
  }
}

配置JSON示例 (config.json):
{
  "project_name": "新项目名称",
  "project_no": "BOC-XXX",
  "client_name": "新甲方",
  "bidder_name": "公司名",
  "knowledge_dir": "./knowledge",
  "output_dir": "./output"
}

依赖: pip install python-docx pdfplumber pypdf
"""

import sys
import os
import json
import argparse
from pathlib import Path

# ── 核心功能 ──────────────────────────────────────

def load_docx(path):
    """加载DOCX，统一处理异常。"""
    try:
        from docx import Document
        return Document(path)
    except ImportError:
        print("❌ 请安装 python-docx: pip install python-docx")
        sys.exit(1)

def extract_tender_info(docx_path):
    """从招标文件提取结构化信息（纯规则，不依赖AI）。"""
    doc = load_docx(docx_path)
    text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
    
    info = {
        "project_name": "",
        "project_no": "",
        "client_name": "",
        "deadline": "",
        "star_requirements": [],
        "qualifications": [],
        "vehicle_count": "",
    }
    
    import re
    
    # 项目名称
    m = re.search(r'项目名称[：:]\s*(.+)', text)
    if m: info["project_name"] = m.group(1).strip()
    
    # 项目编号
    m = re.search(r'(?:项目|采购)编号[：:]\s*([A-Z0-9\-]+)', text)
    if m: info["project_no"] = m.group(1).strip()
    
    # 采购人
    m = re.search(r'采购人[：:]\s*(.+?)(?:$|\n)', text)
    if m: info["client_name"] = m.group(1).strip()
    
    # 截止时间
    m = re.search(r'(?:截止|开启)时间[）)]?[为：:\s]*(\d{4}年\d{1,2}月\d{1,2}日.*?\d{1,2}时\d{1,2}分)', text)
    if m: info["deadline"] = m.group(1)
    
    # ★条款
    for line in text.split('\n'):
        line = line.strip()
        if line.startswith('★') or line.startswith('⭐'):
            info["star_requirements"].append(line[:150])
    
    # 车辆数量
    m = re.search(r'(?:维修车辆|车辆)数量[约共]?\s*(\d+)', text)
    if m: info["vehicle_count"] = m.group(1)
    
    return info

def analyze_bid_structure(docx_path):
    """分析投标书结构。"""
    doc = load_docx(docx_path)
    
    h1_sections = []
    for i, para in enumerate(doc.paragraphs):
        if para.style.name == 'Heading 1':
            h1_sections.append({"index": i, "title": para.text.strip()})
    
    return {
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "sections_count": len(doc.sections),
        "headings_h1": h1_sections,
        "heading_count": len(h1_sections),
        "images": sum(1 for rel in doc.part.rels.values() if "image" in rel.reltype),
    }

def adapt_bid_document(old_path, replacements, output_path):
    """直接在旧投标书上执行文本替换。"""
    from docx import Document
    
    print(f"加载: {old_path}")
    doc = Document(old_path)
    
    changes = 0
    
    # 段落替换
    for para in doc.paragraphs:
        for run in para.runs:
            for old_text, new_text in replacements.items():
                if old_text in run.text:
                    run.text = run.text.replace(old_text, new_text)
                    changes += 1
    
    # 表格替换
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        for old_text, new_text in replacements.items():
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, new_text)
                                changes += 1
    
    # 页眉页脚替换
    for section in doc.sections:
        for header in [section.header, section.first_page_header]:
            if header:
                for para in header.paragraphs:
                    for run in para.runs:
                        for old_text, new_text in replacements.items():
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, new_text)
                                changes += 1
        for footer in [section.footer, section.first_page_footer]:
            if footer:
                for para in footer.paragraphs:
                    for run in para.runs:
                        for old_text, new_text in replacements.items():
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, new_text)
                                changes += 1
    
    doc.save(output_path)
    print(f"✅ 完成: {changes} 处修改 → {output_path}")
    return changes

def check_bid(docx_path):
    """废标检查（纯规则）。"""
    doc = load_docx(docx_path)
    full_text = "\n".join([p.text for p in doc.paragraphs])
    
    checks = []
    
    # 盖章页
    has_seal = "盖章" in full_text
    checks.append(("盖章/签字页", "✅" if has_seal else "❌", "已找到" if has_seal else "缺少!"))
    
    # 法人授权
    has_auth = "授权" in full_text and "法定" in full_text
    checks.append(("法人授权书", "✅" if has_auth else "⚠️", "已找到" if has_auth else "未找到"))
    
    # ★条款
    has_star = "★" in full_text
    checks.append(("★条款响应", "✅" if has_star else "⚠️", "包含★" if has_star else "未包含★条款"))
    
    # 占位符
    placeholders = ["（此处填", "[公司名称]", "XXX公司", "TBD", "TODO", "待填写"]
    found = [w for w in placeholders if w in full_text]
    checks.append(("占位符检查", "❌" if found else "✅", f"发现: {found}" if found else "无"))
    
    # 目录
    has_toc = "目录" in full_text[:3000]
    checks.append(("目录页", "✅" if has_toc else "⚠️", "已找到" if has_toc else "未找到"))
    
    # 报价
    has_quote = "报价" in full_text
    checks.append(("报价部分", "✅" if has_quote else "❌", "已包含" if has_quote else "未包含!"))
    
    # 服务方案
    has_service = "服务方案" in full_text
    checks.append(("服务方案", "✅" if has_service else "⚠️", "已包含" if has_service else "未包含"))
    
    # 汇总
    passed = sum(1 for _, s, _ in checks if s == "✅")
    failed = sum(1 for _, s, _ in checks if s == "❌")
    warned = sum(1 for _, s, _ in checks if s == "⚠️")
    
    print("=" * 50)
    print("废标检查报告")
    print("=" * 50)
    print(f"文件: {os.path.basename(docx_path)}")
    print(f"字符数: {len(full_text)}, 表格: {len(doc.tables)}")
    print(f"结果: ✅{passed} ❌{failed} ⚠️{warned}")
    print()
    for name, status, detail in checks:
        print(f"  {status} {name}: {detail}")
    
    risk = "🔴 高风险" if failed > 0 else ("🟡 需注意" if warned > 2 else "🟢 正常")
    print(f"\n风险等级: {risk}")

def generate_from_knowledge(config_path, output_path):
    """从知识模块生成投标书（从零构建）。"""
    with open(config_path, 'r', encoding='utf-8') as f:
        config = json.load(f)
    
    try:
        from docx import Document
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
    except ImportError:
        print("❌ 需要 python-docx")
        sys.exit(1)
    
    doc = Document()
    
    # 基础样式
    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    
    # 封面
    for _ in range(6):
        doc.add_paragraph()
    
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(config.get("project_name", "投标文件"))
    r.font.size = Pt(22); r.font.bold = True
    
    doc.add_paragraph()
    meta_items = [
        f"项目编号：{config.get('project_no', '')}",
        f"投标人：{config.get('bidder_name', '')}",
        f"日期：{config.get('date', '')}",
    ]
    for item in meta_items:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(item); r.font.size = Pt(14)
    
    # 从知识库读取模块
    knowledge_dir = config.get("knowledge_dir", "./knowledge")
    if os.path.isdir(knowledge_dir):
        for f in sorted(os.listdir(knowledge_dir)):
            if f.endswith('.docx') and f[0].isdigit():
                kdoc = Document(os.path.join(knowledge_dir, f))
                doc.add_page_break()
                for kp in kdoc.paragraphs:
                    if kp.text.strip():
                        new_p = doc.add_paragraph(kp.text)
    
    # 盖章页
    doc.add_page_break()
    for _ in range(8):
        doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("（此页为盖章页）"); r.font.size = Pt(14); r.font.bold = True
    doc.add_paragraph(f"投标人名称（盖章）：{config.get('bidder_name', '')}")
    
    doc.save(output_path)
    print(f"✅ 已生成: {output_path}")

# ── CLI 入口 ──────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="bid-writer-cli — 投标书工具（离线版）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python bid_cli.py analyze-tender 招标文件.docx
  python bid_cli.py analyze-bid 旧投标书.docx
  python bid_cli.py adapt 旧投标书.docx rules.json -o 新投标书.docx
  python bid_cli.py check 投标书.docx
  python bid_cli.py generate config.json -o 输出.docx
        """
    )
    
    subparsers = parser.add_subparsers(dest="command", help="子命令")
    
    # analyze-tender
    p = subparsers.add_parser("analyze-tender", help="解析招标文件")
    p.add_argument("tender_path", help="招标文件路径 (.docx)")
    p.add_argument("--output", "-o", help="输出JSON路径")
    
    # analyze-bid
    p = subparsers.add_parser("analyze-bid", help="分析投标书结构")
    p.add_argument("bid_path", help="投标书路径 (.docx)")
    
    # adapt
    p = subparsers.add_parser("adapt", help="适配旧投标书")
    p.add_argument("old_bid", help="旧投标书路径")
    p.add_argument("rules", help="替换规则JSON文件")
    p.add_argument("--output", "-o", required=True, help="输出路径")
    
    # check
    p = subparsers.add_parser("check", help="废标检查")
    p.add_argument("bid_path", help="投标书路径")
    
    # generate
    p = subparsers.add_parser("generate", help="从知识库生成")
    p.add_argument("config", help="配置JSON文件")
    p.add_argument("--output", "-o", required=True, help="输出路径")
    
    args = parser.parse_args()
    
    if args.command == "analyze-tender":
        info = extract_tender_info(args.tender_path)
        print(json.dumps(info, ensure_ascii=False, indent=2))
        if args.output:
            with open(args.output, 'w', encoding='utf-8') as f:
                json.dump(info, f, ensure_ascii=False, indent=2)
            print(f"已保存: {args.output}")
    
    elif args.command == "analyze-bid":
        info = analyze_bid_structure(args.bid_path)
        print(json.dumps(info, ensure_ascii=False, indent=2))
    
    elif args.command == "adapt":
        with open(args.rules, 'r', encoding='utf-8') as f:
            rules = json.load(f)
        replacements = rules.get("replacements", {})
        if not replacements:
            print("❌ rules.json 中未找到 'replacements' 字段")
            sys.exit(1)
        adapt_bid_document(args.old_bid, replacements, args.output)
    
    elif args.command == "check":
        check_bid(args.bid_path)
    
    elif args.command == "generate":
        generate_from_knowledge(args.config, args.output)
    
    else:
        parser.print_help()

if __name__ == "__main__":
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()
