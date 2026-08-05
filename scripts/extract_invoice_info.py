#!/usr/bin/env python3
"""
PDF 电子发票批量信息提取脚本

扫描指定文件夹中的 PDF 文件，提取发票关键信息（金额、日期、开票方、发票号等），
输出到 JSON 缓存文件，供后续匹配使用。

依赖：pypdf (pip install pypdf)

用法:
    python extract_invoice_info.py <发票文件夹路径> [--output <缓存文件路径>]

示例:
    python extract_invoice_info.py /Users/garway/Documents/Jusen/报销/发票
    python extract_invoice_info.py /Users/garway/Documents/Jusen/报销/发票 --output /tmp/_invoice_cache.json

输出:
    默认输出到 <发票文件夹>/../_invoice_cache.json
    若缓存文件已存在，会合并新数据（不覆盖已有条目）
"""

import sys
import os
import json
import re
import argparse
from pathlib import Path

try:
    from pypdf import PdfReader
except ImportError:
    print("错误: 需要安装 pypdf，请运行: pip install pypdf")
    sys.exit(1)


def extract_text_from_pdf(pdf_path):
    """提取 PDF 文本内容"""
    reader = PdfReader(pdf_path)
    text = ""
    for page in reader.pages:
        text += page.extract_text() + "\n"
    return text


def extract_embedded_xml(pdf_path):
    """提取 PDF 中嵌入的 XML 文件（数电发票常见）"""
    try:
        reader = PdfReader(pdf_path)
        catalog = reader.trailer["/Root"]

        if "/Names" not in catalog:
            return None

        names = catalog["/Names"]
        if "/EmbeddedFiles" not in names:
            return None

        embedded = names["/EmbeddedFiles"]
        if "/Names" not in embedded:
            return None

        file_names = embedded["/Names"]
        for i in range(0, len(file_names), 2):
            name = str(file_names[i])
            file_spec = file_names[i + 1]

            if name.endswith(".xml"):
                if "/EF" in file_spec:
                    ef_stream = file_spec["/EF"]
                    if "/F" in ef_stream:
                        xml_data = ef_stream["/F"].get_data().decode("utf-8", errors="ignore")
                        return xml_data
    except Exception as e:
        pass
    return None


def parse_amount(text):
    """从文本中提取金额"""
    patterns = [
        r"价税合计.*?(\d+[.,]\d{2})",
        r"合计.*?(\d+[.,]\d{2})",
        r"金额.*?(\d+[.,]\d{2})",
        r"￥(\d+[.,]\d{2})",
        r"¥(\d+[.,]\d{2})",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.DOTALL)
        if match:
            amount_str = match.group(1).replace(",", ".")
            try:
                return float(amount_str)
            except ValueError:
                continue
    return None


def parse_date(text):
    """从文本中提取开票日期"""
    patterns = [
        r"开票日期[:\s]*(\d{4}年\d{1,2}月\d{1,2}日)",
        r"开票日期[:\s]*(\d{4}-\d{1,2}-\d{1,2})",
        r"开票日期[:\s]*(\d{4}/\d{1,2}/\d{1,2})",
        r"日期[:\s]*(\d{4}年\d{1,2}月\d{1,2}日)",
        r"(\d{4}-\d{1,2}-\d{1,2})",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            date_str = match.group(1)
            date_str = date_str.replace("年", "-").replace("月", "-").replace("日", "")
            return date_str
    return None


def parse_issuer(text):
    """从文本中提取开票方名称"""
    patterns = [
        r"销售方名称[:\s]*(.+?)(?:\n|$)",
        r"开票方[:\s]*(.+?)(?:\n|$)",
        r"销售方[:\s]*(.+?)(?:\n|$)",
        r"收款方[:\s]*(.+?)(?:\n|$)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            issuer = match.group(1).strip()
            return issuer
    return None


def parse_invoice_no(text):
    """从文本中提取发票号码"""
    patterns = [
        r"发票号码[:\s]*(\d+)",
        r"发票号[:\s]*(\d+)",
        r"票据号码[:\s]*(\d+)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return match.group(1)
    return None


def parse_category(text):
    """根据文本内容判断费用分类"""
    if any(kw in text for kw in ["住宿", "酒店", "宾馆", "民宿"]):
        return "住宿费"
    if any(kw in text for kw in ["餐饮", "餐厅", "饭店", "饮食", "美食"]):
        return "业务招待费"
    if any(kw in text for kw in ["交通运输", "客运", "火车", "高铁", "动车", "航空", "机票", "航班"]):
        return "长途交通费"
    if any(kw in text for kw in ["打车", "网约车", "出行", "代驾"]):
        return "市内交通费"
    return None


def parse_details(text):
    """提取商品/服务明细"""
    patterns = [
        r"货物或应税劳务.*?\n(.+?)(?:\n\n|\n合计)",
        r"项目名称[:\s]*(.+?)(?:\n|$)",
        r"商品名称[:\s]*(.+?)(?:\n|$)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.DOTALL)
        if match:
            details = match.group(1).strip()[:200]
            return details
    return None


def extract_invoice_info(pdf_path):
    """提取单个 PDF 发票的全部信息"""
    text = extract_text_from_pdf(pdf_path)
    xml_data = extract_embedded_xml(pdf_path)

    info = {
        "file": str(pdf_path),
        "filename": os.path.basename(pdf_path),
        "type": "pdf",
        "amount": parse_amount(text),
        "date": parse_date(text),
        "issuer": parse_issuer(text),
        "invoice_no": parse_invoice_no(text),
        "category": parse_category(text),
        "details": parse_details(text),
    }

    if xml_data:
        info["has_xml"] = True
        if not info["amount"]:
            xml_amount = parse_amount(xml_data)
            if xml_amount:
                info["amount"] = xml_amount
        if not info["date"]:
            xml_date = parse_date(xml_data)
            if xml_date:
                info["date"] = xml_date
        if not info["issuer"]:
            xml_issuer = parse_issuer(xml_data)
            if xml_issuer:
                info["issuer"] = xml_issuer
    else:
        info["has_xml"] = False

    return info


def find_itineraries(folder_path):
    """识别行程单文件"""
    itineraries = []
    for f in Path(folder_path).iterdir():
        if f.suffix.lower() == ".pdf" and "行程单" in f.name:
            itineraries.append({
                "file": str(f),
                "filename": f.name,
                "note": "行程单，不参与匹配"
            })
    return itineraries


def find_image_invoices(folder_path):
    """列出图片格式发票（需 Agent 手动识别）"""
    images = []
    for f in Path(folder_path).iterdir():
        if f.suffix.lower() in [".jpg", ".jpeg", ".png"]:
            images.append({
                "file": str(f),
                "filename": f.name,
                "type": "image",
                "note": "图片发票，需Agent视觉识别"
            })
    return images


def main():
    parser = argparse.ArgumentParser(description="PDF 发票批量信息提取")
    parser.add_argument("folder", help="发票文件夹路径")
    parser.add_argument("--output", "-o", help="输出缓存文件路径（默认: 文件夹上级目录的 _invoice_cache.json）")
    args = parser.parse_args()

    folder = Path(args.folder)
    if not folder.is_dir():
        print(f"错误: 文件夹不存在: {folder}")
        sys.exit(1)

    output_path = args.output or str(folder.parent / "_invoice_cache.json")

    # 加载已有缓存（合并模式）
    cache = {"invoices": [], "screenshots": [], "itineraries": []}
    if os.path.exists(output_path):
        with open(output_path, "r", encoding="utf-8") as f:
            existing = json.load(f)
            cache.update(existing)

    existing_files = {item["file"] for item in cache.get("invoices", [])}

    # 扫描 PDF 文件
    pdf_files = sorted(folder.glob("*.pdf"))
    new_count = 0
    for pdf in pdf_files:
        if str(pdf) in existing_files:
            continue
        try:
            info = extract_invoice_info(pdf)
            cache["invoices"].append(info)
            new_count += 1
            amount_str = f"¥{info['amount']:.2f}" if info["amount"] else "未知"
            print(f"  [OK] {pdf.name} → {amount_str} | {info['issuer'] or '未知'} | {info['date'] or '未知'}")
        except Exception as e:
            print(f"  [ERROR] {pdf.name}: {e}")
            cache["invoices"].append({
                "file": str(pdf),
                "filename": pdf.name,
                "type": "pdf",
                "error": str(e),
                "amount": None,
                "date": None,
                "issuer": None,
            })

    # 扫描行程单
    itineraries = find_itineraries(folder)
    existing_itin_files = {item["file"] for item in cache.get("itineraries", [])}
    for itin in itineraries:
        if itin["file"] not in existing_itin_files:
            cache["itineraries"].append(itin)

    # 列出图片发票（需 Agent 手动识别）
    images = find_image_invoices(folder)
    existing_img_files = {item["file"] for item in cache.get("invoices", []) if item.get("type") == "image"}
    new_images = [img for img in images if img["file"] not in existing_img_files]

    # 写入缓存
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)

    print(f"\n{'='*60}")
    print(f"提取完成: 新增 {new_count} 个 PDF 发票")
    print(f"行程单: {len(cache['itineraries'])} 个（不参与匹配）")
    if new_images:
        print(f"图片发票: {len(new_images)} 个（需 Agent 手动识别）:")
        for img in new_images:
            print(f"  - {img['filename']}")
    print(f"缓存文件: {output_path}")
    print(f"缓存中共 {len(cache['invoices'])} 条发票记录")


if __name__ == "__main__":
    main()
