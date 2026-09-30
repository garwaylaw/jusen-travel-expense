#!/usr/bin/env python3
"""
报销单数据验证脚本（2026-09-09 新版 15 列模板）
列结构: A序号 B起始日期 C终止日期 D起始地址 E结束地址 F业务事项
        G长途交通费(飞机) H长途交通费(火车) I住宿费 J市内交通费 K业务招待费
        L私车公用里程费 M其他费用 N误餐费 O小计(=SUM(G:N))

用法: python validate_report.py <excel文件路径>
"""

import sys
import openpyxl

# 列定义（1-based）
COL_SEQ = 1
COL_START = 2
COL_END = 3
COL_ADDR_FROM = 4
COL_ADDR_TO = 5
COL_BIZ = 6
COL_FLY = 7      # G 长途交通费(飞机)
COL_TRAIN = 8    # H 长途交通费(火车)
COL_HOTEL = 9    # I 住宿费
COL_CITY = 10    # J 市内交通费
COL_BIZMEAL = 11 # K 业务招待费
COL_PRIVATE = 12 # L 私车公用
COL_OTHER = 13   # M 其他费用
COL_MEAL = 14    # N 误餐费
COL_SUBTOTAL = 15 # O 小计

# 模板固定结构行（非数据行）
TEMPLATE_LABELS = ("说明", "报销人", "复核人", "部门负责人")


def find_data_range(ws):
    """动态检测数据行范围。合计行 = G列含列合计SUM公式（=SUM(G4:Gxx)）的行"""
    total_row = None
    max_scan = min(ws.max_row, 60)
    for row_num in range(4, max_scan):
        g_val = ws.cell(row=row_num, column=COL_FLY).value
        if isinstance(g_val, str) and g_val.startswith("=SUM("):
            total_row = row_num
            break

    data_rows = []
    for row_num in range(4, total_row if total_row else max_scan):
        seq = ws.cell(row=row_num, column=COL_SEQ).value
        # 序号必须是数字（排除说明行等模板文字行）
        if isinstance(seq, (int, float)):
            data_rows.append(row_num)

    return data_rows, total_row


def validate_report(file_path):
    """验证报销单数据完整性"""
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    errors = []
    warnings = []
    info = []

    data_rows, total_row = find_data_range(ws)

    if not data_rows:
        errors.append("未找到任何数据行")
        return errors, warnings, info

    last_data_row = data_rows[-1]
    scan_limit = total_row if total_row else last_data_row + 5
    info.append(f"数据行范围: Row {data_rows[0]} ~ Row {last_data_row}，共 {len(data_rows)} 行")
    if total_row:
        info.append(f"合计行: Row {total_row}")

    # === 检查1: 序号连贯性 ===
    seq_errors = []
    for i, row_num in enumerate(data_rows, start=1):
        seq = ws.cell(row=row_num, column=COL_SEQ).value
        if seq != i:
            seq_errors.append(f"Row{row_num} 序号={seq}，期望={i}")
    if seq_errors:
        errors.append(f"序号不连贯: {'; '.join(seq_errors)}")
    else:
        info.append("序号连贯性: 通过")

    # === 检查2: O列SUM公式 ===
    formula_errors = []
    for row_num in data_rows:
        o_val = ws.cell(row=row_num, column=COL_SUBTOTAL).value
        expected = f"=SUM(G{row_num}:N{row_num})"
        if o_val != expected:
            formula_errors.append(f"Row{row_num} O列={o_val}，期望={expected}")
    if formula_errors:
        errors.append(f"O列SUM公式错误: {'; '.join(formula_errors)}")
    else:
        info.append("O列SUM公式: 通过")

    # === 检查3: 日期格式 ===
    date_warnings = []
    for row_num in data_rows:
        for col, name in ((COL_START, "起始日期"), (COL_END, "终止日期")):
            v = ws.cell(row=row_num, column=col).value
            if v and not isinstance(v, str):
                date_warnings.append(f"Row{row_num} {name}不是字符串: {v}")
    if date_warnings:
        warnings.append(f"日期格式: {'; '.join(date_warnings)}")
    else:
        info.append("日期格式: 通过")

    # === 检查4: 地址规则（有长途/住宿/市内任一费用即可填地址）===
    addr_warnings = []
    for row_num in data_rows:
        start_addr = ws.cell(row=row_num, column=COL_ADDR_FROM).value
        end_addr = ws.cell(row=row_num, column=COL_ADDR_TO).value
        has_transport = any(
            ws.cell(row=row_num, column=c).value
            for c in (COL_FLY, COL_TRAIN, COL_HOTEL, COL_CITY)
        )
        if (start_addr or end_addr) and not has_transport:
            addr_warnings.append(f"Row{row_num} 有地址但无长途/住宿/市内交通费")
        if not (start_addr or end_addr) and has_transport:
            addr_warnings.append(f"Row{row_num} 有长途/住宿/市内费用但未填地址")
    if addr_warnings:
        warnings.append(f"地址规则: {'; '.join(addr_warnings)}")
    else:
        info.append("地址规则: 通过")

    # === 检查5: 误餐费条件 ===
    meal_warnings = []
    for row_num in data_rows:
        meal = ws.cell(row=row_num, column=COL_MEAL).value
        business = ws.cell(row=row_num, column=COL_BIZ).value
        has_qualifying = any(
            ws.cell(row=row_num, column=c).value
            for c in (COL_FLY, COL_TRAIN, COL_HOTEL, COL_CITY)
        )
        if business == "代驾费":
            if meal:
                meal_warnings.append(f"Row{row_num} 代驾费行不应有误餐费")
            continue
        if meal and not has_qualifying:
            meal_warnings.append(f"Row{row_num} 有误餐费但无长途/住宿/市内交通费")
    if meal_warnings:
        warnings.append(f"误餐费条件: {'; '.join(meal_warnings)}")
    else:
        info.append("误餐费条件: 通过")

    # === 检查6: 合计金额 ===
    col_map = {
        "长途交通费(飞机)": COL_FLY, "长途交通费(火车)": COL_TRAIN,
        "住宿费": COL_HOTEL, "市内交通费": COL_CITY, "业务招待费": COL_BIZMEAL,
        "私车公用里程费": COL_PRIVATE, "其他费用": COL_OTHER, "误餐费": COL_MEAL,
    }
    sums = {}
    for name, col in col_map.items():
        total = sum(
            ws.cell(row=row_num, column=col).value or 0
            for row_num in data_rows
            if isinstance(ws.cell(row=row_num, column=col).value, (int, float))
        )
        sums[name] = total

    grand_total = sum(sums.values())
    info.append("各列合计:")
    for name, val in sums.items():
        if val > 0:
            info.append(f"  {name}: {val:.2f}")
    info.append(f"  总计: {grand_total:.2f}")

    # === 检查7: 残留数据（说明行/签字行等模板结构除外）===
    residue_errors = []
    for row_num in range(last_data_row + 1, scan_limit):
        for col in range(1, 15):
            cell = ws.cell(row=row_num, column=col)
            if cell.value is None:
                continue
            # 合计行的公式列正常
            if row_num == total_row and isinstance(cell.value, str) and cell.value.startswith("=SUM"):
                continue
            # 模板固定文字（说明/签字）
            if isinstance(cell.value, str) and any(k in str(cell.value) for k in TEMPLATE_LABELS):
                continue
            residue_errors.append(f"Row{row_num} Col{col} 有残留数据: {cell.value}")
    if residue_errors:
        errors.append(f"残留数据: {'; '.join(residue_errors)}")
    else:
        info.append("残留数据: 无")

    # === 检查8: 日期连续性 ===
    continuity_errors = []
    prev_end = None
    for row_num in data_rows:
        business = ws.cell(row=row_num, column=COL_BIZ).value
        if business == "代驾费":
            continue
        start_date = ws.cell(row=row_num, column=COL_START).value
        end_date = ws.cell(row=row_num, column=COL_END).value
        if prev_end and start_date:
            try:
                prev_m, prev_d = map(int, str(prev_end).split("-"))
                curr_m, curr_d = map(int, str(start_date).split("-"))
                if curr_m * 100 + curr_d != prev_m * 100 + prev_d:
                    continuity_errors.append(
                        f"Row{row_num} 起始日期={start_date}，上一行终止日期={prev_end}，不连续"
                    )
            except (ValueError, AttributeError):
                pass
        if end_date:
            prev_end = end_date
    if continuity_errors:
        warnings.append(f"日期连续性: {'; '.join(continuity_errors)}")
    else:
        info.append("日期连续性: 通过")

    return errors, warnings, info


def main():
    if len(sys.argv) < 2:
        print("用法: python validate_report.py <excel文件路径>")
        sys.exit(1)

    file_path = sys.argv[1]
    try:
        errors, warnings, info = validate_report(file_path)
    except Exception as e:
        print(f"验证失败: {e}")
        sys.exit(1)

    print("=" * 60)
    print("报销单数据验证报告")
    print("=" * 60)

    print("\n--- 基本信息 ---")
    for line in info:
        print(f"  {line}")

    if warnings:
        print("\n--- 警告 ---")
        for w in warnings:
            print(f"  [WARNING] {w}")

    if errors:
        print("\n--- 错误 ---")
        for e in errors:
            print(f"  [ERROR] {e}")
        print(f"\n验证结果: 发现 {len(errors)} 个错误，{len(warnings)} 个警告")
        sys.exit(1)
    else:
        print(f"\n验证结果: 通过 (0个错误, {len(warnings)}个警告)")
        sys.exit(0)


if __name__ == "__main__":
    main()
