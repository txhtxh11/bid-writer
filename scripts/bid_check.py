#!/usr/bin/env python3
"""废标检查：自动检查投标书中的常见问题。"""
import sys
import os


def check_bid_document(docx_path: str, tender_requirements: dict = None) -> dict:
    """检查投标书常见问题，返回检查报告。"""
    try:
        from docx import Document
    except ImportError:
        return {"error": "需要安装 python-docx"}
    doc = Document(docx_path)
    full_text = "\n".join([p.text for p in doc.paragraphs])
    page_estimate = len(full_text) // 1500 + 1
    report = {
        "文件": os.path.basename(docx_path),
        "全文字符数": len(full_text),
        "估计页数": page_estimate,
        "检查项": []
    }

    def add_check(name, status, detail=""):
        report["检查项"].append({"检查项": name, "状态": status, "详情": detail})

    # 盖章页
    has_seal = any("盖章" in p.text or "签字" in p.text for p in doc.paragraphs)
    add_check("盖章/签字页", "✅" if has_seal else "❌", "已找到" if has_seal else "缺少盖章/签字页！")

    # 法人授权书
    has_auth = any("授权" in p.text and ("法人" in p.text or "法定" in p.text) for p in doc.paragraphs)
    add_check("法人授权书", "✅" if has_auth else "⚠️", "已找到" if has_auth else "未找到，请确认是否需要")

    # 项目名称出现次数
    if tender_requirements and "项目名称" in tender_requirements:
        pname = tender_requirements["项目名称"]
        add_check(f"项目名称 '{pname}' 出现次数", "✅", f"出现 {full_text.count(pname)} 次")

    # 占位符检查
    suspicious = ["（此处填公司名）", "[公司名称]", "XXX公司", "TBD", "TODO", "待填写"]
    for word in suspicious:
        if word in full_text:
            add_check(f"占位符 '{word}'", "❌", "发现占位符，请替换为实际内容！")

    # 目录
    first_paras = "\n".join([p.text for p in doc.paragraphs[:10]])
    has_toc = "目录" in first_paras
    add_check("目录页", "✅" if has_toc else "⚠️", "前10段中找到目录" if has_toc else "前10段未找到目录")

    # 投标函
    has_letter = any("投标函" in p.text or "投标书" in p.text for p in doc.paragraphs[:20])
    add_check("投标函", "✅" if has_letter else "⚠️", "已找到" if has_letter else "未找到投标函")

    # 表格
    add_check("表格数量", "ℹ️", f"文档包含 {len(doc.tables)} 个表格")

    # 必须响应条款
    if tender_requirements and "必须响应条款" in tender_requirements:
        for i, clause in enumerate(tender_requirements["必须响应条款"]):
            found = clause[:20] in full_text
            add_check(
                f"必须响应条款 {i+1}",
                "✅" if found else "❌",
                f"{clause[:50]}..." + ("" if found else " [未响应！]")
            )

    # 技术参数
    if tender_requirements and "技术参数" in tender_requirements:
        for param in tender_requirements["技术参数"]:
            pid = param.get("编号", "")
            preq = param.get("要求", "")
            found = preq[:20] in full_text if preq else False
            add_check(
                f"技术参数 {pid}",
                "✅" if found else "❌",
                f"{preq[:50]}..." + ("" if found else " [未找到响应！]")
            )

    # 汇总
    passed = sum(1 for item in report["检查项"] if item["状态"] == "✅")
    failed = sum(1 for item in report["检查项"] if item["状态"] == "❌")
    warning = sum(1 for item in report["检查项"] if item["状态"] == "⚠️")
    report["汇总"] = {
        "总检查项": len(report["检查项"]),
        "通过": passed, "失败": failed, "警告": warning,
        "风险等级": "🔴 高风险" if failed > 0 else ("🟡 需注意" if warning > 2 else "🟢 正常")
    }
    return report


def format_report(report: dict) -> str:
    lines = [
        "# 废标检查报告", "",
        f"**文件**: {report['文件']}",
        f"**全文字符数**: {report['全文字符数']}",
        f"**估计页数**: {report['估计页数']}", "",
    ]
    if "汇总" in report:
        s = report["汇总"]
        lines += [
            "## 汇总",
            f"- 总检查项: {s['总检查项']} | ✅ {s['通过']} | ❌ {s['失败']} | ⚠️ {s['警告']}",
            f"- **风险等级**: {s['风险等级']}", "",
        ]
    lines += ["## 详细检查", "", "| 检查项 | 状态 | 详情 |", "|--------|------|------|"]
    for item in report.get("检查项", []):
        lines.append(f"| {item['检查项']} | {item['状态']} | {item['详情']} |")
    return "\n".join(lines)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python bid_check.py <bid_docx_path>")
        sys.exit(1)
    docx_path = sys.argv[1]
    if not os.path.exists(docx_path):
        print(f"文件不存在: {docx_path}")
        sys.exit(1)
    report = check_bid_document(docx_path)
    print(format_report(report))
