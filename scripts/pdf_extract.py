#!/usr/bin/env python3
"""PDF文本提取：支持文字型PDF和扫描型PDF。"""
import sys
import os

def extract_text_from_pdf(pdf_path: str) -> str:
    """从PDF提取文本，优先使用pdfplumber，降级使用pypdf。"""
    text = ""
    # 方法1: pdfplumber（推荐）
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            for i, page in enumerate(pdf.pages):
                page_text = page.extract_text()
                if page_text:
                    text += f"\n--- Page {i+1} ---\n{page_text}"
        if text.strip():
            return text
    except ImportError:
        pass
    except Exception:
        pass
    # 方法2: pypdf
    try:
        from pypdf import PdfReader
        reader = PdfReader(pdf_path)
        for i, page in enumerate(reader.pages):
            page_text = page.extract_text()
            if page_text:
                text += f"\n--- Page {i+1} ---\n{page_text}"
        if text.strip():
            return text
    except ImportError:
        pass
    except Exception:
        pass
    # 可能为扫描件
    if not text.strip():
        print("警告: 可能是扫描型PDF，需要OCR处理")
        return ""
    return text


def extract_tables_from_pdf(pdf_path: str) -> list:
    """提取PDF中的表格。"""
    tables = []
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            for i, page in enumerate(pdf.pages):
                page_tables = page.extract_tables()
                for t in page_tables:
                    tables.append({"page": i + 1, "rows": len(t), "data": t})
    except ImportError:
        pass
    return tables


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python pdf_extract.py <pdf_path>")
        sys.exit(1)
    pdf_path = sys.argv[1]
    if not os.path.exists(pdf_path):
        print(f"文件不存在: {pdf_path}")
        sys.exit(1)
    text = extract_text_from_pdf(pdf_path)
    print(text)
    tables = extract_tables_from_pdf(pdf_path)
    if tables:
        print(f"\n\n===== 发现 {len(tables)} 个表格 =====")
        for t in tables:
            print(f"\n[表格 - 第{t['page']}页, {t['rows']}行]")
            for i, row in enumerate(t['data'][:3]):
                print(" | ".join(str(c) if c else "" for c in row))
            if t['rows'] > 3:
                print(f"... (还有 {t['rows'] - 3} 行)")
