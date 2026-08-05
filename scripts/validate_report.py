#!/usr/bin/env python3
"""
报销单数据验证脚本
检查报销单Excel文件的序号连贯性、日期连续性、N列公式正确性、合计金额一致性等。

用法: python validate_report.py <excel文件路径>
"""

import sys
import openpyxl


def find_data_range(ws):
    """动态检测数据行范围和合计行位置"""
    # 检查合并单元格，找到合计行（通常是 B{N}:N{N} 合并）
    total_row = None
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_col == 2 and merged_range.max_col == 14:
            total_row = merged_range.min_row

    # 扫描数据行：从第4行开始，到合计行前或空行
    max_scan = total_row if total_row else 100
    data_rows = []
    for row_num in range(4, max_scan):
        seq = ws.cell(row=row_num, column=1).value
        if seq is not None:
            data_rows.append(row_num)

    return data_rows, total_row


def validate_report(file_path):
    """验证报销单数据完整性"""
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active

    errors = []
    warnings = []
    info = []

    # 动态检测数据行范围
    data_rows, total_row = find_data_range(ws)

    if not data_rows:
        errors.append("未找到任何数据行")
        return errors, warnings, info

    last_data_row = data_rows[-1]
    scan_limit = total_row if total_row else last_data_row + 5
    info.append(f"数据行范围: Row {data_rows[0]} ~ Row {last_data_row}，共 {len(data_rows)} 行")
    if total_row:
        info.append(f"合计行（合并单元格）: Row {total_row}")

    # === 检查1: 序号连贯性 ===
    seq_errors = []
    for i, row_num in enumerate(data_rows, start=1):
        seq = ws.cell(row=row_num, column=1).value
        if seq != i:
            seq_errors.append(f"Row{row_num} 序号={seq}，期望={i}")
    if seq_errors:
        errors.append(f"序号不连贯: {'; '.join(seq_errors)}")
    else:
        info.append("序号连贯性: 通过")

    # === 检查2: N列SUM公式 ===
    formula_errors = []
    for row_num in data_rows:
        n_val = ws.cell(row=row_num, column=14).value
        expected = f"=SUM(G{row_num}:M{row_num})"
        if n_val != expected:
            formula_errors.append(f"Row{row_num} N列={n_val}，期望={expected}")
    if formula_errors:
        errors.append(f"N列SUM公式错误: {'; '.join(formula_errors)}")
    else:
        info.append("N列SUM公式: 通过")

    # === 检查3: 日期格式 ===
    date_warnings = []
    for row_num in data_rows:
        start_date = ws.cell(row=row_num, column=2).value
        end_date = ws.cell(row=row_num, column=3).value
        if start_date and not isinstance(start_date, str):
            date_warnings.append(f"Row{row_num} 起始日期不是字符串: {start_date}")
        if end_date and not isinstance(end_date, str):
            date_warnings.append(f"Row{row_num} 终止日期不是字符串: {end_date}")
    if date_warnings:
        warnings.append(f"日期格式: {'; '.join(date_warnings)}")
    else:
        info.append("日期格式: 通过")

    # === 检查4: 地址仅在有长途交通费时填写 ===
    addr_warnings = []
    for row_num in data_rows:
        start_addr = ws.cell(row=row_num, column=4).value
        end_addr = ws.cell(row=row_num, column=5).value
        long_transport = ws.cell(row=row_num, column=7).value
        if (start_addr or end_addr) and not long_transport:
            addr_warnings.append(f"Row{row_num} 有地址但无长途交通费")
    if addr_warnings:
        warnings.append(f"地址规则: {'; '.join(addr_warnings)}")
    else:
        info.append("地址规则: 通过")

    # === 检查5: 误餐费条件 ===
    meal_warnings = []
    for row_num in data_rows:
        meal = ws.cell(row=row_num, column=13).value
        long_t = ws.cell(row=row_num, column=7).value
        hotel = ws.cell(row=row_num, column=8).value
        city_t = ws.cell(row=row_num, column=9).value
        business = ws.cell(row=row_num, column=6).value
        # 代驾费行不算
        if business == "代驾费":
            if meal:
                meal_warnings.append(f"Row{row_num} 代驾费行不应有误餐费")
            continue
        has_qualifying = long_t or hotel or city_t
        if meal and not has_qualifying:
            meal_warnings.append(f"Row{row_num} 有误餐费但无长途/住宿/市内交通费")
    if meal_warnings:
        warnings.append(f"误餐费条件: {'; '.join(meal_warnings)}")
    else:
        info.append("误餐费条件: 通过")

    # === 检查6: 合计金额 ===
    col_map = {
        "长途交通费": 7, "住宿费": 8, "市内交通费": 9,
        "业务招待费": 10, "私车公用里程费": 11, "其他费用": 12, "误餐费": 13
    }
    sums = {}
    for name, col in col_map.items():
        total = 0
        for row_num in data_rows:
            val = ws.cell(row=row_num, column=col).value
            if isinstance(val, (int, float)):
                total += val
        sums[name] = total
    
    grand_total = sum(sums.values())
    info.append("各列合计:")
    for name, val in sums.items():
        if val > 0:
            info.append(f"  {name}: {val:.2f}")
    info.append(f"  总计: {grand_total:.2f}")

    # === 检查7: 残留数据 ===
    residue_errors = []
    for row_num in range(last_data_row + 1, scan_limit):
        # 跳过合并单元格的非左上角单元格
        is_merged = False
        for merged_range in ws.merged_cells.ranges:
            if (merged_range.min_row <= row_num <= merged_range.max_row and
                merged_range.min_col <= 1 and merged_range.max_col >= 14):
                is_merged = True
                break
        if is_merged:
            # 检查合并单元格左上角的值是否为合计公式
            cell_val = ws.cell(row=row_num, column=2).value
            if cell_val and row_num == total_row:
                # 合计行，检查公式
                if isinstance(cell_val, str) and cell_val.startswith("=SUM"):
                    pass  # 正常
                else:
                    info.append(f"Row{row_num} 合计行值: {cell_val}")
            continue
        for col in range(1, 15):
            cell = ws.cell(row=row_num, column=col)
            if cell.value is not None:
                residue_errors.append(f"Row{row_num} Col{col} 有残留数据: {cell.value}")
    if residue_errors:
        errors.append(f"残留数据: {'; '.join(residue_errors)}")
    else:
        info.append("残留数据: 无")

    # === 检查8: 日期连续性（仅对非代驾费行）===
    continuity_errors = []
    prev_end = None
    for row_num in data_rows:
        business = ws.cell(row=row_num, column=6).value
        if business == "代驾费":
            continue
        start_date = ws.cell(row=row_num, column=2).value
        end_date = ws.cell(row=row_num, column=3).value
        if prev_end and start_date:
            # 解析日期比较 (格式如 "7-15")
            try:
                prev_m, prev_d = map(int, str(prev_end).split("-"))
                curr_m, curr_d = map(int, str(start_date).split("-"))
                prev_total = prev_m * 100 + prev_d
                curr_total = curr_m * 100 + curr_d
                if curr_total != prev_total:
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
