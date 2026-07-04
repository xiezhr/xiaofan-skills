#!/usr/bin/env python3
"""
sync_sheet_to_feishu.py - Batch sync database table structure to Feishu spreadsheet.

Each table gets its own sheet, formatted according to the template at:
https://ecngf20nfe10.feishu.cn/sheets/PIxisGBTuhA6hutYKuGcWAp5nnf

Usage:
  # Initial full sync (creates new spreadsheet)
  python sync_sheet_to_feishu.py --config sync_config.json --metadata baseline_metadata.json --initial

  # Resume interrupted sync
  python sync_sheet_to_feishu.py --config sync_config.json --metadata baseline_metadata.json --resume

  # Rebuild from scratch
  python sync_sheet_to_feishu.py --config sync_config.json --metadata baseline_metadata.json --rebuild

  # Test mode: only process N tables
  python sync_sheet_to_feishu.py --config sync_config.json --metadata baseline_metadata.json --initial --test 3
"""

import json
import sys
import os
import subprocess
import shutil
import time
import argparse
from datetime import datetime


# ========== Helper Functions ==========

def find_lark_cli():
    """Find lark-cli executable path."""
    cli = shutil.which("lark-cli")
    if cli:
        return cli
    if sys.platform == "win32":
        cli = shutil.which("lark-cli.cmd")
        if cli:
            return cli
        known = os.path.expanduser(
            "~/.workbuddy/binaries/node/cli-connector-packages/lark-cli.cmd"
        )
        if os.path.exists(known):
            return known
    return "lark-cli"


def call_lark_cli(args, stdin_content=None, timeout=120):
    """Call lark-cli with shell=True for Windows compatibility."""
    cli = find_lark_cli()
    parts = [f'"{cli}"']
    for arg in args:
        if arg == "-":
            parts.append(arg)
        elif " " in arg or '"' in arg:
            parts.append(f'"{arg}"')
        else:
            parts.append(arg)
    cmd_str = " ".join(parts)
    result = subprocess.run(
        cmd_str,
        input=stdin_content,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=timeout,
        shell=True,
    )
    return result


def format_data_type(col, db_type="oracle"):
    """Format column data type string."""
    dtype = (col.get("data_type") or "").upper()
    length = col.get("data_length")
    precision = col.get("data_precision")
    scale = col.get("data_scale")

    varchar_types = {"VARCHAR", "VARCHAR2", "CHAR", "NVARCHAR2", "NCHAR",
                     "NVARCHAR", "TINYTEXT", "TINYBLOB", "VARBINARY"}
    if dtype in varchar_types:
        return f"{dtype}({length})" if length else dtype

    blob_types = {"TEXT", "CLOB", "BLOB", "LONG", "NCLOB", "BFILE", "XMLTYPE",
                  "MEDIUMTEXT", "MEDIUMBLOB", "LONGTEXT", "LONGBLOB", "JSON",
                  "JSONB", "UUID", "BYTEA"}
    if dtype in blob_types:
        return dtype

    date_types = {"DATE", "DATETIME", "TIMESTAMP", "TIME", "YEAR", "TIMESTAMPTZ",
                  "TIMESTAMPLTZ", "SMALLDATETIME", "INTERVAL DAY TO SECOND",
                  "INTERVAL YEAR TO MONTH"}
    if dtype in date_types or dtype.startswith("TIMESTAMP"):
        return dtype

    number_types = {"NUMBER", "DECIMAL", "NUMERIC", "DEC"}
    if dtype in number_types:
        if precision is not None:
            if scale is not None and scale > 0:
                return f"{dtype}({precision},{scale})"
            return f"{dtype}({precision})"
        return dtype

    int_types = {"INT", "INTEGER", "BIGINT", "SMALLINT", "TINYINT", "MEDIUMINT",
                 "SERIAL", "BIGSERIAL", "SMALLSERIAL"}
    if dtype in int_types:
        return dtype

    float_types = {"FLOAT", "DOUBLE", "REAL", "DOUBLE PRECISION",
                   "BINARY_FLOAT", "BINARY_DOUBLE"}
    if dtype in float_types:
        if precision is not None:
            return f"{dtype}({precision})"
        return dtype

    bool_types = {"BOOL", "BOOLEAN", "BIT"}
    if dtype in bool_types:
        return dtype

    if length:
        return f"{dtype}({length})"
    return dtype


def map_nullable(flag):
    """Map nullable flag to display string."""
    if flag is None:
        return ""
    s = str(flag).upper().strip()
    if s in ("N", "NO", "0", "FALSE"):
        return "NN"
    return ""


def sanitize(val):
    """Sanitize value for display."""
    if val is None:
        return ""
    return str(val).strip()


def get_sheet_title(table_name, table_info, used_titles=None):
    """Generate a valid Feishu sheet title (Chinese preferred).

    Uses table_comment if available, otherwise falls back to table_name.
    Ensures uniqueness and Feishu-valid naming (no invalid chars, <=31 chars).
    """
    used_titles = used_titles or set()
    comment = sanitize(table_info.get("table_comment", ""))
    base = comment or table_name

    # Remove characters that are invalid in sheet names
    invalid_chars = "\\/:*?\"<>|[]\n\r\t"
    for ch in invalid_chars:
        base = base.replace(ch, "_")
    base = base.replace("  ", " ").strip()

    # Truncate to 31 chars (Excel/Feishu sheet name limit)
    base = base[:31].strip()
    if not base:
        base = table_name[:31]

    title = base
    suffix = 1
    while title in used_titles:
        suffix_str = f"_{suffix}"
        title = base[:31 - len(suffix_str)] + suffix_str
        suffix += 1

    used_titles.add(title)
    return title


# ========== Style Presets (matching template) ==========

THIN_BORDER = {
    "top": {"color": "#000000", "style": "solid", "weight": "thin"},
    "bottom": {"color": "#000000", "style": "solid", "weight": "thin"},
    "left": {"color": "#000000", "style": "solid", "weight": "thin"},
    "right": {"color": "#000000", "style": "solid", "weight": "thin"},
}

STYLE_TITLE = {
    "background_color": "#D9E1F2",
    "font_color": "#000000",
    "font_size": 18,
    "font_weight": "bold",
    "horizontal_alignment": "center",
    "vertical_alignment": "middle",
}

STYLE_INFO = {
    "background_color": "#E2EFDA",
    "font_color": "#000000",
    "font_size": 13,
    "font_weight": "bold",
    "horizontal_alignment": "left",
    "vertical_alignment": "middle",
}

STYLE_SECTION_DESC = {
    "background_color": "#E2EFDA",
    "font_color": "#000000",
    "font_size": 13,
    "font_weight": "bold",
    "vertical_alignment": "bottom",
}

STYLE_DESC_TEXT = {
    "background_color": "#FFF2CC",
    "font_color": "#000000",
    "font_size": 13,
    "vertical_alignment": "bottom",
}

STYLE_OLD_DATE = {
    "background_color": "#FFF2CC",
    "font_color": "#808080",
    "font_size": 12,
    "font_style": "italic",
    "vertical_alignment": "bottom",
}

STYLE_SECTION_DATA = {
    "background_color": "#D6DCE4",
    "font_color": "#000000",
    "font_size": 13,
    "font_weight": "bold",
    "vertical_alignment": "bottom",
}

STYLE_HEADER = {
    "background_color": "#4472C4",
    "font_color": "#FFFFFF",
    "font_size": 13,
    "font_weight": "bold",
    "horizontal_alignment": "center",
    "vertical_alignment": "middle",
}

STYLE_DATA = {
    "font_color": "#000000",
    "font_size": 13,
    "horizontal_alignment": "left",
    "vertical_alignment": "middle",
}

# Directory sheet styles
STYLE_DIR_HEADER = {
    "background_color": "#4472C4",
    "font_color": "#FFFFFF",
    "font_size": 13,
    "font_weight": "bold",
    "horizontal_alignment": "center",
    "vertical_alignment": "middle",
}

STYLE_DIR_DATA = {
    "font_color": "#000000",
    "font_size": 13,
    "horizontal_alignment": "left",
    "vertical_alignment": "middle",
}

STYLE_DIR_LINK = {
    "font_color": "#0000EE",
    "font_line": "underline",
    "font_size": 13,
    "horizontal_alignment": "left",
    "vertical_alignment": "middle",
}


# ========== Cell Building ==========

def build_table_cells(table_name, table_info, today_str, db_type="oracle"):
    """Build 2D cells array for a single table sheet."""
    cols = table_info.get("columns", [])
    pks = table_info.get("primary_keys", [])
    indexes = table_info.get("indexes", {})
    comment = sanitize(table_info.get("table_comment", ""))

    # Unique index columns (excluding PK constraint)
    unique_cols = []
    for idx_name, idx_info in indexes.items():
        uniqueness = idx_info.get("uniqueness", "")
        if uniqueness == "UNIQUE" and idx_name.upper() not in [
            p.get("constraint_name", "").upper() for p in pks
        ]:
            idx_cols = [c["column_name"] for c in idx_info.get("columns", [])]
            unique_cols.extend(idx_cols)

    desc_parts = [comment or table_name]
    if unique_cols:
        desc_parts.append(f"唯一索引列: {'、'.join(unique_cols)}")
    desc_text = " | ".join(desc_parts)

    pk_names = "、".join(p.get("column_name", "") for p in pks) if pks else "无"

    total_rows = 7 + len(cols)
    cells = [[{} for _ in range(7)] for _ in range(total_rows)]

    def set_cell(row, col, value, style, border=True):
        cell = {"value": value}
        if style:
            cell["cell_styles"] = style
        if border:
            cell["border_styles"] = THIN_BORDER
        cells[row][col] = cell

    # Row 0: Title
    set_cell(0, 0, "数据库表结构定义", STYLE_TITLE)
    for c in range(1, 7):
        cells[0][c] = {"cell_styles": STYLE_TITLE, "border_styles": THIN_BORDER}

    # Row 1: Info
    info_values = ["表名称", "", table_name, "", "未分类", "日期", today_str]
    for c, val in enumerate(info_values):
        set_cell(1, c, val, STYLE_INFO)

    # Row 2: Section "表用途及描述"
    set_cell(2, 0, "表用途及描述", STYLE_SECTION_DESC)
    for c in range(1, 7):
        cells[2][c] = {"cell_styles": STYLE_SECTION_DESC, "border_styles": THIN_BORDER}

    # Row 3: Description text
    set_cell(3, 0, desc_text, STYLE_DESC_TEXT)
    for c in range(1, 7):
        cells[3][c] = {"cell_styles": STYLE_DESC_TEXT, "border_styles": THIN_BORDER}

    # Row 4: Old doc date
    set_cell(4, 0, "", STYLE_OLD_DATE)
    for c in range(1, 7):
        cells[4][c] = {"cell_styles": STYLE_OLD_DATE, "border_styles": THIN_BORDER}

    # Row 5: Section "数据组成信息"
    set_cell(5, 0, "数据组成信息", STYLE_SECTION_DATA)
    for c in range(1, 7):
        cells[5][c] = {"cell_styles": STYLE_SECTION_DATA, "border_styles": THIN_BORDER}

    # Row 6: Column headers
    headers = ["序号", "名称", "数据类型", "中文名称", "缺省值", "是否可空", "注释"]
    for c, h in enumerate(headers):
        set_cell(6, c, h, STYLE_HEADER)

    # Row 7+: Data
    for idx, col in enumerate(cols):
        row = 7 + idx
        col_name = sanitize(col.get("column_name", ""))
        data_type = format_data_type(col, db_type)
        default_val = sanitize(col.get("data_default", ""))
        nullable = map_nullable(col.get("nullable"))
        col_comment = sanitize(col.get("column_comment", ""))

        values = [str(idx + 1), col_name, data_type, col_comment,
                  default_val, nullable, col_comment]
        for c, val in enumerate(values):
            set_cell(row, c, val, STYLE_DATA)

    return cells, total_rows


# ========== Sheet Operations ==========

def create_spreadsheet(title):
    """Create a new Feishu spreadsheet. Returns (url, default_sheet_id)."""
    result = call_lark_cli([
        "sheets", "+workbook-create",
        "--title", title,
        "--as", "user",
    ], timeout=60)

    if result.returncode != 0:
        print(f"Error creating spreadsheet: {result.stderr[:300]}")
        return None, None

    try:
        resp = json.loads(result.stdout)
        token = None
        url = None
        if "data" in resp:
            data = resp["data"]
            # Format: data.spreadsheet.spreadsheet_token / data.spreadsheet.url
            if "spreadsheet" in data:
                sp = data["spreadsheet"]
                token = sp.get("spreadsheet_token")
                url = sp.get("url")
            # Fallback: data.spreadsheet_token
            elif "spreadsheet_token" in data:
                token = data["spreadsheet_token"]
            elif "token" in data:
                token = data["token"]

        if not token:
            print(f"Could not parse token from: {result.stdout[:300]}")
            return None, None

        if not url:
            url = f"https://ecngf20nfe10.feishu.cn/sheets/{token}"

        # Get default sheet ID
        info_result = call_lark_cli([
            "sheets", "+workbook-info",
            "--url", url,
            "--as", "user",
        ], timeout=60)

        default_sheet_id = None
        if info_result.returncode == 0:
            info_resp = json.loads(info_result.stdout)
            if "data" in info_resp:
                sheets_list = info_resp["data"].get("sheets", [])
                if sheets_list:
                    default_sheet_id = sheets_list[0].get("sheet_id")

        return url, default_sheet_id
    except (json.JSONDecodeError, KeyError) as e:
        print(f"Error parsing response: {e}")
        print(f"Response: {result.stdout[:300]}")
        return None, None


def create_table_sheet(spreadsheet_url, table_name, sheet_title, table_info,
                       today_str, db_type="oracle"):
    """Create a sheet for one table and write all data.
    Returns (sheet_id, success, error_msg).
    """
    # Step 1: Create sheet with title
    result = call_lark_cli([
        "sheets", "+sheet-create",
        "--url", spreadsheet_url,
        "--title", sheet_title,
        "--row-count", str(max(200, 7 + len(table_info.get("columns", [])) + 10)),
        "--col-count", "7",
        "--as", "user",
    ], timeout=60)

    if result.returncode != 0:
        return None, False, f"sheet-create: {result.stderr[:200]}"

    try:
        resp = json.loads(result.stdout)
        sheet_id = resp["data"]["sheet_id"]
    except (json.JSONDecodeError, KeyError) as e:
        return None, False, f"parse sheet_id: {e}, out: {result.stdout[:200]}"

    # Step 2: Build cells and batch operations
    cells, total_rows = build_table_cells(table_name, table_info, today_str, db_type)

    ops = [
        {"shortcut": "+cells-set", "input": {
            "sheet_id": sheet_id,
            "range": f"A1:G{total_rows}",
            "cells": cells
        }},
        {"shortcut": "+cells-merge", "input": {"sheet_id": sheet_id, "range": "A1:G1"}},
        {"shortcut": "+cells-merge", "input": {"sheet_id": sheet_id, "range": "A3:G3"}},
        {"shortcut": "+cells-merge", "input": {"sheet_id": sheet_id, "range": "A4:G4"}},
        {"shortcut": "+cells-merge", "input": {"sheet_id": sheet_id, "range": "A5:G5"}},
        {"shortcut": "+cells-merge", "input": {"sheet_id": sheet_id, "range": "A6:G6"}},
        {"shortcut": "+dim-freeze", "input": {
            "sheet_id": sheet_id, "dimension": "row", "count": 7
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "A", "type": "pixel", "size": 60
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "B", "type": "pixel", "size": 200
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "C", "type": "pixel", "size": 160
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "D", "type": "pixel", "size": 200
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "E", "type": "pixel", "size": 100
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "F", "type": "pixel", "size": 80
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "G", "type": "pixel", "size": 300
        }},
    ]

    # Save operations to temp file
    ops_file = os.path.join(os.getcwd(), "_batch_ops.json")
    with open(ops_file, "w", encoding="utf-8") as f:
        json.dump(ops, f, ensure_ascii=False)

    ops_size = os.path.getsize(ops_file)

    # If payload too large (>500KB), split: cells-set separately, then batch rest
    if ops_size > 500000:
        cells_payload = json.dumps(cells, ensure_ascii=False)
        result = call_lark_cli([
            "sheets", "+cells-set",
            "--url", spreadsheet_url,
            "--sheet-id", sheet_id,
            "--range", f"A1:G{total_rows}",
            "--cells", "-",
            "--as", "user",
        ], stdin_content=cells_payload, timeout=120)

        if result.returncode != 0:
            return sheet_id, False, f"cells-set(large): {result.stderr[:200]}"

        # Batch only formatting ops (skip cells-set)
        fmt_ops = ops[1:]
        with open(ops_file, "w", encoding="utf-8") as f:
            json.dump(fmt_ops, f, ensure_ascii=False)

    # Execute batch-update
    result = call_lark_cli([
        "sheets", "+batch-update",
        "--url", spreadsheet_url,
        "--operations", "@_batch_ops.json",
        "--as", "user",
        "--yes",
    ], timeout=120)

    if result.returncode != 0:
        # Fallback: try cells-set + formatting separately
        cells_payload = json.dumps(cells, ensure_ascii=False)
        result2 = call_lark_cli([
            "sheets", "+cells-set",
            "--url", spreadsheet_url,
            "--sheet-id", sheet_id,
            "--range", f"A1:G{total_rows}",
            "--cells", "-",
            "--as", "user",
        ], stdin_content=cells_payload, timeout=120)

        if result2.returncode != 0:
            return sheet_id, False, f"batch+cells-set both failed: {result.stderr[:200]}"

        # Try formatting without cells-set
        fmt_ops = ops[1:]
        with open(ops_file, "w", encoding="utf-8") as f:
            json.dump(fmt_ops, f, ensure_ascii=False)

        result3 = call_lark_cli([
            "sheets", "+batch-update",
            "--url", spreadsheet_url,
            "--operations", "@_batch_ops.json",
            "--as", "user",
            "--yes",
        ], timeout=120)

        if result3.returncode != 0:
            # At least cells were written, formatting may be missing
            return sheet_id, True, "cells OK, formatting partial"

    return sheet_id, True, ""


def write_directory_sheet(spreadsheet_url, sheet_id, table_sheet_map,
                          sheet_titles, tables_meta):
    """Write directory sheet with table names and hyperlinks."""
    # Rename sheet to "目录"
    result = call_lark_cli([
        "sheets", "+sheet-rename",
        "--url", spreadsheet_url,
        "--sheet-id", sheet_id,
        "--title", "目录",
        "--as", "user",
    ], timeout=60)
    if result.returncode != 0:
        print(f"  Warning: rename directory sheet: {result.stderr[:200]}")

    # Build directory cells
    total_rows = 1 + len(table_sheet_map)
    cells = [[{} for _ in range(4)] for _ in range(total_rows)]

    # Header row
    headers = ["序号", "表名称", "表描述", "字段数"]
    for c, h in enumerate(headers):
        cells[0][c] = {
            "value": h,
            "cell_styles": STYLE_DIR_HEADER,
            "border_styles": THIN_BORDER
        }

    # Data rows with hyperlinks
    for idx, (table_name, _sid) in enumerate(sorted(table_sheet_map.items()), 1):
        row = idx
        table_info = tables_meta.get(table_name, {})
        comment = sanitize(table_info.get("table_comment", ""))
        cols_count = len(table_info.get("columns", []))
        sheet_title = sheet_titles.get(table_name, table_name[:31])
        display_name = comment or table_name

        # Col A: 序号
        cells[row][0] = {
            "value": str(idx),
            "cell_styles": STYLE_DIR_DATA,
            "border_styles": THIN_BORDER
        }
        # Col B: 表名称 (Chinese preferred, with hyperlink)
        cells[row][1] = {
            "value": display_name,
            "cell_styles": STYLE_DIR_LINK,
            "border_styles": THIN_BORDER,
            "rich_text": [{
                "link": f"#'{sheet_title}'!A1",
                "text": display_name,
                "type": "link"
            }]
        }
        # Col C: 表描述 (English table name shown here for clarity)
        cells[row][2] = {
            "value": table_name,
            "cell_styles": STYLE_DIR_DATA,
            "border_styles": THIN_BORDER
        }
        # Col D: 字段数
        cells[row][3] = {
            "value": str(cols_count),
            "cell_styles": STYLE_DIR_DATA,
            "border_styles": THIN_BORDER
        }

    # Write in batches of 200 rows
    batch_size = 200
    for batch_start in range(0, total_rows, batch_size):
        batch_end = min(batch_start + batch_size, total_rows)
        batch_cells = cells[batch_start:batch_end]
        start_row = batch_start + 1
        end_row = batch_end
        range_str = f"A{start_row}:D{end_row}"

        payload = json.dumps(batch_cells, ensure_ascii=False)
        result = call_lark_cli([
            "sheets", "+cells-set",
            "--url", spreadsheet_url,
            "--sheet-id", sheet_id,
            "--range", range_str,
            "--cells", "-",
            "--as", "user",
        ], stdin_content=payload, timeout=120)

        if result.returncode != 0:
            print(f"  Warning: directory rows {start_row}-{end_row}: "
                  f"{result.stderr[:200]}")

    # Set column widths + freeze
    ops = [
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "A", "type": "pixel", "size": 60
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "B", "type": "pixel", "size": 250
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "C", "type": "pixel", "size": 400
        }},
        {"shortcut": "+cols-resize", "input": {
            "sheet_id": sheet_id, "range": "D", "type": "pixel", "size": 80
        }},
        {"shortcut": "+dim-freeze", "input": {
            "sheet_id": sheet_id, "dimension": "row", "count": 1
        }},
    ]

    ops_file = os.path.join(os.getcwd(), "_dir_ops.json")
    with open(ops_file, "w", encoding="utf-8") as f:
        json.dump(ops, f, ensure_ascii=False)

    result = call_lark_cli([
        "sheets", "+batch-update",
        "--url", spreadsheet_url,
        "--operations", "@_dir_ops.json",
        "--as", "user",
        "--yes",
    ], timeout=60)

    return result.returncode == 0


# ========== Constants ==========

MAX_SHEETS_PER_SPREADSHEET = 200  # Feishu limit is ~250, use 200 for safety


# ========== Main ==========

def main():
    parser = argparse.ArgumentParser(
        description="Sync DB table structure to Feishu spreadsheet"
    )
    parser.add_argument("--config", required=True, help="Config JSON file")
    parser.add_argument("--metadata", required=True, help="Metadata JSON file")
    parser.add_argument("--initial", action="store_true",
                        help="Initial full sync (creates new spreadsheet)")
    parser.add_argument("--rebuild", action="store_true",
                        help="Rebuild from scratch")
    parser.add_argument("--resume", action="store_true",
                        help="Resume from progress file")
    parser.add_argument("--test", type=int, default=0,
                        help="Test mode: only process N tables")
    args = parser.parse_args()

    # Load config
    with open(args.config, "r", encoding="utf-8") as f:
        config = json.load(f)

    # Load metadata
    with open(args.metadata, "r", encoding="utf-8") as f:
        meta = json.load(f)

    tables = meta["tables"]
    db_type = meta.get("stats", {}).get(
        "db_type", config.get("database", {}).get("type", "oracle")
    )
    today_str = datetime.now().strftime("%Y/%m/%d")

    # Progress file
    progress_file = os.path.join(
        os.path.dirname(os.path.abspath(args.config)), "sync_progress.json"
    )

    # Determine mode
    if args.initial or args.rebuild:
        print("Creating first spreadsheet...")
        spreadsheet_url, default_sheet_id = create_spreadsheet("数据库表结构文档(1)")
        if not spreadsheet_url:
            print("Failed to create spreadsheet!")
            return
        print(f"  URL: {spreadsheet_url}")
        print(f"  Default sheet ID: {default_sheet_id}")

        progress = {
            "spreadsheets": [{
                "url": spreadsheet_url,
                "directory_sheet_id": default_sheet_id,
                "table_count": 0,
                "title": "数据库表结构文档(1)",
            }],
            "current_spreadsheet_idx": 0,
            "current_sheet_count": 1,  # 1 for the directory sheet
            "completed_tables": {},
            "failed_tables": {},
            "sheet_titles": {},
            "start_time": datetime.now().isoformat(),
        }
        with open(progress_file, "w", encoding="utf-8") as f:
            json.dump(progress, f, ensure_ascii=False, indent=2)

    elif args.resume or os.path.exists(progress_file):
        with open(progress_file, "r", encoding="utf-8") as f:
            progress = json.load(f)
        print(f"Resuming: {len(progress['completed_tables'])} tables already done.")
        print(f"  Spreadsheets: {len(progress['spreadsheets'])}")
    else:
        print("No progress file. Use --initial to start.")
        return

    # Process tables
    total = len(tables)
    completed = progress["completed_tables"]
    failed = progress.get("failed_tables", {})
    sheet_titles = progress.get("sheet_titles", {})
    used_titles = set(sheet_titles.values())
    spreadsheets = progress["spreadsheets"]
    current_sheet_count = progress.get("current_sheet_count", 1)

    table_names = sorted(tables.keys())
    if args.test > 0:
        table_names = table_names[:args.test]
        total = len(table_names)

    for i, table_name in enumerate(table_names, 1):
        if table_name in completed:
            continue

        table_info = tables[table_name]
        cols_count = len(table_info.get("columns", []))

        # Check if current spreadsheet is full
        if current_sheet_count >= MAX_SHEETS_PER_SPREADSHEET:
            # Write directory for current spreadsheet
            cur_idx = progress["current_spreadsheet_idx"]
            cur_sp = spreadsheets[cur_idx]
            cur_completed = {
                t: s for t, s in completed.items()
                if s  # all completed tables in this spreadsheet
            }
            # Filter to only tables in current spreadsheet
            cur_tables = {}
            all_table_names = list(completed.keys())
            # Tables in current spreadsheet are the ones added since last split
            # Use the table_count field to determine
            prev_count = sum(
                sp["table_count"] for sp in spreadsheets[:cur_idx]
            )
            cur_table_names = all_table_names[prev_count:]
            cur_table_map = {t: completed[t] for t in cur_table_names}
            cur_sheet_titles = {t: sheet_titles[t] for t in cur_table_names
                                if t in sheet_titles}

            print(f"\n  Spreadsheet {cur_idx + 1} full ({current_sheet_count} sheets). "
                  f"Writing directory ({len(cur_table_map)} tables)...")
            write_directory_sheet(
                cur_sp["url"],
                cur_sp["directory_sheet_id"],
                cur_table_map,
                cur_sheet_titles,
                tables
            )
            cur_sp["table_count"] = len(cur_table_map)

            # Create new spreadsheet
            sp_num = len(spreadsheets) + 1
            sp_title = f"数据库表结构文档({sp_num})"
            print(f"  Creating spreadsheet {sp_num}: {sp_title}")
            new_url, new_dir_id = create_spreadsheet(sp_title)
            if not new_url:
                print(f"  FATAL: Failed to create spreadsheet {sp_num}!")
                break
            print(f"  New URL: {new_url}")

            spreadsheets.append({
                "url": new_url,
                "directory_sheet_id": new_dir_id,
                "table_count": 0,
                "title": sp_title,
            })
            progress["current_spreadsheet_idx"] = len(spreadsheets) - 1
            current_sheet_count = 1  # 1 for directory sheet
            spreadsheet_url = new_url
        else:
            spreadsheet_url = spreadsheets[progress["current_spreadsheet_idx"]]["url"]

        # Compute Chinese sheet title (or fallback to table name)
        sheet_title = get_sheet_title(table_name, table_info, used_titles)

        print(f"[{i}/{total}] {table_name} ({cols_count} cols) -> {sheet_title}...",
              end="", flush=True)

        retries = 0
        max_retries = 3
        success = False
        sheet_id = None
        error_msg = ""

        while retries < max_retries and not success:
            if retries > 0:
                print(f" (retry {retries})", end="", flush=True)
                time.sleep(3)

            sheet_id, success, error_msg = create_table_sheet(
                spreadsheet_url, table_name, sheet_title, table_info, today_str, db_type
            )
            retries += 1

        if success:
            completed[table_name] = sheet_id
            sheet_titles[table_name] = sheet_title
            current_sheet_count += 1
            if table_name in failed:
                del failed[table_name]
            print(" OK")
        else:
            failed[table_name] = error_msg
            print(f" FAILED: {error_msg}")

        # Save progress every 10 tables
        if i % 10 == 0:
            progress["completed_tables"] = completed
            progress["failed_tables"] = failed
            progress["sheet_titles"] = sheet_titles
            progress["current_sheet_count"] = current_sheet_count
            progress["spreadsheets"] = spreadsheets
            with open(progress_file, "w", encoding="utf-8") as f:
                json.dump(progress, f, ensure_ascii=False, indent=2)
            elapsed = len(completed)
            print(f"  Progress: {elapsed}/{total} done, {len(failed)} failed, "
                  f"sheet {current_sheet_count}/{MAX_SHEETS_PER_SPREADSHEET}")

        # Small delay to avoid rate limits
        time.sleep(0.3)

    # Save final progress
    progress["completed_tables"] = completed
    progress["failed_tables"] = failed
    progress["sheet_titles"] = sheet_titles
    progress["current_sheet_count"] = current_sheet_count
    progress["spreadsheets"] = spreadsheets
    progress["end_time"] = datetime.now().isoformat()
    with open(progress_file, "w", encoding="utf-8") as f:
        json.dump(progress, f, ensure_ascii=False, indent=2)

    # Write directory sheet for the last spreadsheet
    if completed:
        cur_idx = progress["current_spreadsheet_idx"]
        cur_sp = spreadsheets[cur_idx]
        # Tables in the last spreadsheet
        prev_count = sum(sp["table_count"] for sp in spreadsheets[:cur_idx])
        all_table_names = list(completed.keys())
        cur_table_names = all_table_names[prev_count:]
        cur_table_map = {t: completed[t] for t in cur_table_names}
        cur_sheet_titles = {t: sheet_titles[t] for t in cur_table_names
                            if t in sheet_titles}

        print(f"\nWriting directory sheet for spreadsheet {cur_idx + 1} "
              f"({len(cur_table_map)} tables)...")
        write_directory_sheet(
            cur_sp["url"],
            cur_sp["directory_sheet_id"],
            cur_table_map,
            cur_sheet_titles,
            tables
        )
        cur_sp["table_count"] = len(cur_table_map)

    # Summary
    print(f"\n{'='*60}")
    print(f"Sync complete!")
    print(f"  Total: {total}")
    print(f"  Completed: {len(completed)}")
    print(f"  Failed: {len(failed)}")
    print(f"  Spreadsheets: {len(spreadsheets)}")
    for idx, sp in enumerate(spreadsheets):
        print(f"    [{idx+1}] {sp['title']}: {sp['table_count']} tables")
        print(f"        URL: {sp['url']}")

    if failed:
        print(f"\nFailed tables:")
        for name, err in list(failed.items())[:10]:
            print(f"  {name}: {err}")

    # Update config with all spreadsheet URLs
    config["feishu"]["sheet_urls"] = [sp["url"] for sp in spreadsheets]
    config["feishu"]["sheet_url"] = spreadsheets[0]["url"] if spreadsheets else ""
    with open(args.config, "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
