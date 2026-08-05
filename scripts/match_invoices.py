#!/usr/bin/env python3
"""
发票与报销单自动匹配脚本

读取报销单 Excel 和发票缓存 JSON，按金额、日期、分类进行匹配，
输出匹配对照表。支持金额容差匹配和多张发票合并匹配。

依赖：openpyxl (pip install openpyxl)

用法:
    python match_invoices.py <报销单Excel路径> <缓存JSON路径>

示例:
    python match_invoices.py /path/to/报销单.xlsx /path/to/_invoice_cache.json

输出:
    打印匹配对照表到终端，并可选输出到 JSON 文件
"""

import sys
import os
import json
import argparse
from datetime import datetime
from collections import defaultdict

try:
    import openpyxl
except ImportError:
    print("错误: 需要安装 openpyxl，请运行: pip install openpyxl")
    sys.exit(1)


# 报销单列定义
COL_SEQ = 1        # 序号
COL_START_DATE = 2 # 起始日期
COL_END_DATE = 3   # 终止日期
COL_START_ADDR = 4 # 起始地址
COL_END_ADDR = 5   # 结束地址
COL_BUSINESS = 6   # 业务事项
COL_LONG_T = 7     # 长途交通费
COL_HOTEL = 8      # 住宿费
COL_CITY_T = 9     # 市内交通费
COL_ENTERTAIN = 10 # 业务招待费
COL_PRIVATE = 11   # 私车公用里程费
COL_OTHER = 12     # 其他费用
COL_MEAL = 13      # 误餐费
COL_TOTAL = 14     # 小计

# 费用列映射
EXPENSE_COLS = {
    "长途交通费": COL_LONG_T,
    "住宿费": COL_HOTEL,
    "市内交通费": COL_CITY_T,
    "业务招待费": COL_ENTERTAIN,
    "私车公用里程费": COL_PRIVATE,
    "其他费用": COL_OTHER,
    "误餐费": COL_MEAL,
}

# 金额容差（元）
TOLERANCE = 5.0


def read_expense_items(excel_path):
    """读取报销单中的费用项目"""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    items = []
    for row_num in range(4, 50):
        seq = ws.cell(row=row_num, column=COL_SEQ).value
        if seq is None:
            break

        start_date = ws.cell(row=row_num, column=COL_START_DATE).value
        end_date = ws.cell(row=row_num, column=COL_END_DATE).value
        business = ws.cell(row=row_num, column=COL_BUSINESS).value or ""

        # 提取各费用列的金额
        expenses = {}
        for name, col in EXPENSE_COLS.items():
            val = ws.cell(row=row_num, column=col).value
            if val is not None and isinstance(val, (int, float)):
                expenses[name] = val

        if not expenses:
            continue

        for exp_name, amount in expenses.items():
            items.append({
                "row": row_num,
                "seq": seq,
                "start_date": str(start_date) if start_date else "",
                "end_date": str(end_date) if end_date else "",
                "business": business,
                "expense_type": exp_name,
                "amount": amount,
            })

    return items


def load_cache(cache_path):
    """加载发票缓存 JSON"""
    with open(cache_path, "r", encoding="utf-8") as f:
        return json.load(f)


def normalize_date(date_str):
    """将日期统一为 (month, day) 元组"""
    if not date_str:
        return None
    date_str = str(date_str)
    # 处理 "2026-07-14" 格式
    parts = date_str.replace("/", "-").replace("年", "-").replace("月", "-").replace("日", "").split("-")
    if len(parts) >= 3:
        try:
            return (int(parts[-3]), int(parts[-2]))
        except ValueError:
            pass
    # 处理 "7-14" 格式
    parts = date_str.split("-")
    if len(parts) == 2:
        try:
            return (int(parts[0]), int(parts[1]))
        except ValueError:
            pass
    return None


def dates_close(date1, date2, max_diff_days=1):
    """判断两个日期是否相近"""
    d1 = normalize_date(date1)
    d2 = normalize_date(date2)
    if not d1 or not d2:
        return True  # 无法判断时默认相近
    # 简单比较：月份和日期差
    diff = abs(d1[0] * 31 + d1[1] - d2[0] * 31 - d2[1])
    return diff <= max_diff_days


def match_items(expense_items, invoices):
    """匹配报销单项目与发票"""
    results = []
    used_invoices = set()

    for item in expense_items:
        best_match = None
        best_diff = float("inf")
        candidates = []

        for inv in invoices:
            if inv.get("file") in used_invoices:
                continue
            if inv.get("amount") is None:
                continue

            # 分类匹配
            inv_category = inv.get("category", "")
            if inv_category and inv_category != item["expense_type"]:
                # 尝试模糊匹配（如"住宿"匹配"住宿费"）
                if inv_category[:2] not in item["expense_type"]:
                    continue

            # 日期匹配
            if not dates_close(item["start_date"], inv.get("date", ""), max_diff_days=2):
                continue

            diff = abs(item["amount"] - inv["amount"])
            if diff <= TOLERANCE:
                candidates.append((inv, diff))
                if diff < best_diff:
                    best_diff = diff
                    best_match = inv

        if best_match:
            used_invoices.add(best_match["file"])
            diff_str = f"差¥{best_diff:.2f}" if best_diff > 0.01 else ""
            results.append({
                "row": item["row"],
                "seq": item["seq"],
                "expense_type": item["expense_type"],
                "amount": item["amount"],
                "date": item["start_date"],
                "business": item["business"],
                "matched_invoice": best_match["filename"],
                "invoice_amount": best_match["amount"],
                "invoice_issuer": best_match.get("issuer", ""),
                "status": "✅" if best_diff < 0.01 else "✅(容差)",
                "note": diff_str,
            })
        elif len(candidates) > 1:
            # 多个候选，标记为需确认
            inv_names = [c[0]["filename"] for c in candidates]
            results.append({
                "row": item["row"],
                "seq": item["seq"],
                "expense_type": item["expense_type"],
                "amount": item["amount"],
                "date": item["start_date"],
                "business": item["business"],
                "matched_invoice": " | ".join(inv_names),
                "invoice_amount": None,
                "invoice_issuer": "",
                "status": "⚠️",
                "note": f"多个候选({len(candidates)}个)，需确认",
            })
        else:
            results.append({
                "row": item["row"],
                "seq": item["seq"],
                "expense_type": item["expense_type"],
                "amount": item["amount"],
                "date": item["start_date"],
                "business": item["business"],
                "matched_invoice": "—",
                "invoice_amount": None,
                "invoice_issuer": "",
                "status": "❌",
                "note": "无匹配发票",
            })

    # 检查多张发票合并匹配
    unmatched_items = [r for r in results if r["status"] == "❌"]
    unused_invoices = [inv for inv in invoices if inv.get("file") not in used_invoices and inv.get("amount")]

    for item in unmatched_items:
        # 尝试找到同分类、同日期的多张发票合计
        same_category_invoices = [
            inv for inv in unused_invoices
            if inv.get("category", "") in ("", item["expense_type"]) or
               inv.get("category", "")[:2] in item["expense_type"]
        ]
        same_date_invoices = [
            inv for inv in same_category_invoices
            if dates_close(item["date"], inv.get("date", ""), max_diff_days=3)
        ]

        if same_date_invoices:
            total = sum(inv["amount"] for inv in same_date_invoices)
            if abs(total - item["amount"]) <= TOLERANCE:
                inv_names = [inv["filename"] for inv in same_date_invoices]
                for inv in same_date_invoices:
                    used_invoices.add(inv["file"])
                results = [r for r in results if not (r["row"] == item["row"] and r["expense_type"] == item["expense_type"])]
                results.append({
                    "row": item["row"],
                    "seq": item["seq"],
                    "expense_type": item["expense_type"],
                    "amount": item["amount"],
                    "date": item["date"],
                    "business": item["business"],
                    "matched_invoice": " | ".join(inv_names),
                    "invoice_amount": total,
                    "invoice_issuer": same_date_invoices[0].get("issuer", ""),
                    "status": "✅(合并)",
                    "note": f"{len(same_date_invoices)}张发票合计",
                })
                unused_invoices = [inv for inv in unused_invoices if inv.get("file") not in used_invoices]

    # 找出多余的发票
    extra_invoices = [inv for inv in invoices if inv.get("file") not in used_invoices and inv.get("amount")]

    return results, extra_invoices


def print_results(results, extra_invoices, itineraries):
    """打印匹配对照表"""
    print("=" * 100)
    print("发票匹配对照表")
    print("=" * 100)

    print(f"\n{'序号':>4} {'日期':>6} {'费用类型':<10} {'报销金额':>10} {'对应发票':<40} {'发票金额':>10} {'状态':<8} {'备注'}")
    print("-" * 100)

    for r in results:
        inv_amount = f"¥{r['invoice_amount']:.2f}" if r["invoice_amount"] else "—"
        print(f"{r['seq']:>4} {r['date']:>6} {r['expense_type']:<10} ¥{r['amount']:>9.2f} {r['matched_invoice']:<40} {inv_amount:>10} {r['status']:<8} {r['note']}")

    print("-" * 100)

    # 统计
    matched = sum(1 for r in results if r["status"].startswith("✅"))
    partial = sum(1 for r in results if r["status"].startswith("⚠️"))
    unmatched = sum(1 for r in results if r["status"].startswith("❌"))
    print(f"\n匹配统计: ✅ {matched}  ⚠️ {partial}  ❌ {unmatched}  (共 {len(results)} 项)")

    if extra_invoices:
        print(f"\n{'='*60}")
        print(f"多余的发票（报销单中无对应项目）: {len(extra_invoices)} 张")
        print("-" * 60)
        for inv in extra_invoices:
            amount = f"¥{inv['amount']:.2f}" if inv.get("amount") else "未知"
            issuer = inv.get("issuer", "") or ""
            print(f"  {inv['filename']:<40} {amount:>10}  {issuer}")
        print("请用户确认这些发票是否需要添加到报销单中。")

    if itineraries:
        print(f"\n{'='*60}")
        print(f"行程单（不参与匹配）: {len(itineraries)} 个")
        print("-" * 60)
        for itin in itineraries:
            print(f"  {itin['filename']}")

    print(f"\n{'='*60}")


def main():
    parser = argparse.ArgumentParser(description="发票与报销单自动匹配")
    parser.add_argument("excel", help="报销单 Excel 文件路径")
    parser.add_argument("cache", help="发票缓存 JSON 文件路径")
    args = parser.parse_args()

    if not os.path.exists(args.excel):
        print(f"错误: Excel 文件不存在: {args.excel}")
        sys.exit(1)
    if not os.path.exists(args.cache):
        print(f"错误: 缓存文件不存在: {args.cache}")
        sys.exit(1)

    expense_items = read_expense_items(args.excel)
    cache = load_cache(args.cache)
    invoices = cache.get("invoices", [])
    itineraries = cache.get("itineraries", [])

    print(f"读取报销单: {len(expense_items)} 个费用项目")
    print(f"读取发票缓存: {len(invoices)} 张发票, {len(itineraries)} 个行程单\n")

    results, extra_invoices = match_items(expense_items, invoices)
    print_results(results, extra_invoices, itineraries)


if __name__ == "__main__":
    main()
