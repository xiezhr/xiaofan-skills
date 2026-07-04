#!/usr/bin/env python3
"""
解析旧的 Oracle 表结构 Excel 文档，提取业务知识（中文名、注释、索引）。

用法:
    python parse_old_doc.py 旧文档.xls -o old_excel_data.json
"""

import xlrd
import json
import argparse
import os
from datetime import datetime, timedelta


def excel_date_to_str(val):
    """将 Excel 日期数字转为字符串"""
    if isinstance(val, float) and 40000 < val < 50000:
        base = datetime(1899, 12, 30)
        dt = base + timedelta(days=int(val))
        return dt.strftime("%Y-%m-%d")
    return str(val).strip()


def parse(excel_path, output_file):
    print("=" * 60)
    print("旧 Excel 文档解析")
    print(f"文件: {excel_path}")
    print("=" * 60)

    wb = xlrd.open_workbook(excel_path)

    # --- 解析表目录 Sheet ---
    print("\n[1/3] 解析表目录...")
    toc_sheet_name = None
    for name in wb.sheet_names():
        if '目录' in name:
            toc_sheet_name = name
            break
    if toc_sheet_name is None:
        toc_sheet_name = wb.sheet_names()[0]
    print(f"  目录Sheet: {toc_sheet_name}")

    sh_toc = wb.sheet_by_name(toc_sheet_name)
    toc_data = []
    for r in range(1, sh_toc.nrows):
        toc_data.append({
            "business": str(sh_toc.cell_value(r, 0)).strip(),
            "table_name": str(sh_toc.cell_value(r, 1)).strip(),
            "description": str(sh_toc.cell_value(r, 2)).strip(),
            "create_date": excel_date_to_str(sh_toc.cell_value(r, 3)),
            "link": str(sh_toc.cell_value(r, 4)).strip(),
            "exec_status": str(sh_toc.cell_value(r, 5)).strip(),
        })
    print(f"  目录中共 {len(toc_data)} 条记录")

    # --- 解析每张表的 Sheet ---
    print("\n[2/3] 解析各表Sheet...")
    table_details = {}
    parse_errors = []

    for i, entry in enumerate(toc_data):
        sheet_name = entry["link"]
        tn = entry["table_name"].upper()

        try:
            sh = wb.sheet_by_name(sheet_name)
        except xlrd.XLRDError:
            parse_errors.append(f"Sheet未找到: {sheet_name}")
            continue

        if sh.nrows < 6:
            parse_errors.append(f"Sheet行数不足: {sheet_name}")
            continue

        def safe_cell(r, c):
            if c < sh.ncols:
                val = sh.cell_value(r, c)
                return excel_date_to_str(val) if isinstance(val, float) else str(val).strip()
            return ""

        raw_table_name = safe_cell(1, 2)
        raw_business = safe_cell(1, 4)
        raw_date = safe_cell(1, 6)
        raw_index_sql = safe_cell(1, 7)
        raw_table_desc = str(sh.cell_value(3, 0)).strip()

        # 解析字段（行6+）
        columns = []
        for r in range(6, sh.nrows):
            col_name = str(sh.cell_value(r, 1)).strip() if 1 < sh.ncols else ""
            if not col_name:
                continue
            columns.append({
                "seq": str(sh.cell_value(r, 0)).strip() if 0 < sh.ncols else "",
                "column_name": col_name.upper(),
                "data_type": str(sh.cell_value(r, 2)).strip() if 2 < sh.ncols else "",
                "chinese_name": str(sh.cell_value(r, 3)).strip() if 3 < sh.ncols else "",
                "default_value": str(sh.cell_value(r, 4)).strip() if 4 < sh.ncols else "",
                "nullable_raw": str(sh.cell_value(r, 5)).strip() if 5 < sh.ncols else "",
                "comment": str(sh.cell_value(r, 6)).strip() if 6 < sh.ncols else "",
            })

        table_details[tn] = {
            "sheet_name": sheet_name,
            "business": entry["business"] or raw_business,
            "description": entry["description"] or raw_table_desc,
            "doc_date": entry["create_date"] or raw_date,
            "index_sql": raw_index_sql,
            "column_count": len(columns),
            "columns": columns,
        }

    print(f"  成功解析 {len(table_details)} 张表")
    if parse_errors:
        print(f"  解析异常: {len(parse_errors)} 个")

    # --- 输出 ---
    output = {
        "total_tables": len(table_details),
        "toc": toc_data,
        "table_details": table_details,
        "parse_errors": parse_errors,
    }

    with open(output_file, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    file_size_kb = os.path.getsize(output_file) / 1024
    print(f"\n解析完成: {output_file} ({file_size_kb:.1f} KB)")
    print(f"共计 {len(table_details)} 张表")
    return output


def main():
    parser = argparse.ArgumentParser(description="解析旧的表结构 Excel 文档")
    parser.add_argument("excel_path", help="旧 Excel 文档路径 (.xls)")
    parser.add_argument("-o", "--output", default="old_excel_data.json", help="输出 JSON 文件路径")
    args = parser.parse_args()
    parse(args.excel_path, args.output)


if __name__ == "__main__":
    main()
