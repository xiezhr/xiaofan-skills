#!/usr/bin/env python3
"""
数据库表结构文档生成器（通用版，支持 Oracle / MySQL / PostgreSQL / SQLite）。

模式一：从已有 JSON 生成
    python generate_doc.py -m db_metadata.json -o 输出.xlsx [-d old_data.json]

模式二：一键完成（连库提取 + 生成）
    python generate_doc.py --conn "oracle://user/pass@host:port/service" [-d old.xls] -o 输出.xlsx
    python generate_doc.py --conn "mysql://user/pass@host:port/dbname" -o 输出.xlsx
    python generate_doc.py --conn "postgresql://user/pass@host:port/dbname" -o 输出.xlsx
    python generate_doc.py --conn "sqlite:///path/to/file.db" -o 输出.xlsx

模式三：分步指定连接参数
    python generate_doc.py --db-type mysql -u user -p pass -H host -P 3306 -D dbname [-d old.xls] -o 输出.xlsx

模板选择（--template）:
    classic  — 经典商务蓝（默认）
    minimal  — 极简线条
    dark     — 深灰紧凑
    fresh    — 清新绿白
"""

import json
import re
import os
import sys
import argparse
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink


# ========== 清洗函数 ==========
def sanitize_text(val):
    if val is None:
        return ""
    s = str(val)
    illegal = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')
    s = illegal.sub('', s)
    s = s.replace('\n', ' ').replace('\r', ' ')
    return s.strip()


def sanitize_sheet_name(name):
    illegal_chars = r'[\\/*?:\[\]\']'
    name = re.sub(illegal_chars, '_', name)
    if len(name) > 31:
        name = name[:31]
    return name.strip()


# ========== 模板加载 ==========

# 内置兜底模板（resources/templates/ 目录不可用时使用）
_FALLBACK_TEMPLATE = {
    'name': '经典商务蓝(内置)',
    'font_name': '宋体',
    'title_size': 14, 'title_bold': True, 'title_color': '000000', 'title_fill': 'D9E1F2',
    'info_fill': 'E2EFDA', 'info_color': '000000',
    'desc_fill': 'FFF2CC', 'desc_color': '000000',
    'header_fill': '4472C4', 'header_color': 'FFFFFF', 'header_bold': True,
    'body_size': 10, 'body_new_color': '1F4E79', 'body_changed_color': 'FF8C00',
    'unique_fill': 'C6EFCE', 'toc_link_color': '0563C1', 'toc_new_color': '1F4E79',
    'section_fill': 'B4C6E7', 'new_section_fill': 'FFF2CC', 'section_color': '000000',
    'border_style': 'thin', 'border_color': '000000',
    'col_widths': {'A': 6, 'B': 28, 'C': 22, 'D': 24, 'E': 16, 'F': 10, 'G': 40, 'H': 5},
    'toc_col_widths': {'A': 6, 'B': 14, 'C': 32, 'D': 30, 'E': 8, 'F': 10, 'G': 36, 'H': 3},
    'title_row_height': 24, 'info_row_height': 22, 'desc_row_height': 22,
}


def _get_templates_dir():
    """返回 resources/templates 目录的绝对路径（相对于本脚本位置）。"""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(script_dir, '..', 'resources', 'templates')


def load_templates():
    """
    扫描 resources/templates/ 目录下所有 .json 文件，返回 {模板名: 配置} 字典。
    文件名（不含 .json）即为模板名。以 _ 开头的文件会被跳过。
    如果目录不存在或为空，返回内置兜底模板。
    """
    templates_dir = _get_templates_dir()
    templates = {}

    if os.path.isdir(templates_dir):
        for fname in sorted(os.listdir(templates_dir)):
            if not fname.endswith('.json'):
                continue
            tname = fname[:-5]  # 去掉 .json
            if tname.startswith('_'):
                continue
            fpath = os.path.join(templates_dir, fname)
            try:
                with open(fpath, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                # 跳过含 _comment 的示例文件
                if '_comment' in cfg:
                    continue
                # 基本校验：必须有 name 字段
                if 'name' not in cfg:
                    print(f"  警告: 跳过模板 {fname}（缺少 name 字段）")
                    continue
                templates[tname] = cfg
            except (json.JSONDecodeError, IOError) as e:
                print(f"  警告: 加载模板 {fname} 失败: {e}")

    if not templates:
        templates['classic'] = _FALLBACK_TEMPLATE
        print("  (使用内置兜底模板)")

    return templates


def build_styles(t):
    """根据模板字典构建所有 Font / Fill / Border / Alignment 对象。"""
    fn = t['font_name']
    bs = t['body_size']

    return {
        'title_font': Font(name=fn, size=t['title_size'], bold=t['title_bold'], color=t['title_color']),
        'title_font_new': Font(name=fn, size=t['title_size'], bold=t['title_bold'], color=t['body_new_color']),
        'title_fill': PatternFill(start_color=t['title_fill'], end_color=t['title_fill'], fill_type='solid'),

        'info_font': Font(name=fn, size=bs, bold=True, color=t['info_color']),
        'info_fill': PatternFill(start_color=t['info_fill'], end_color=t['info_fill'], fill_type='solid'),

        'desc_font': Font(name=fn, size=bs, color=t['desc_color']),
        'desc_fill': PatternFill(start_color=t['desc_fill'], end_color=t['desc_fill'], fill_type='solid'),

        'header_font': Font(name=fn, size=bs, bold=t['header_bold'], color=t['header_color']),
        'header_fill': PatternFill(start_color=t['header_fill'], end_color=t['header_fill'], fill_type='solid'),

        'body_font': Font(name=fn, size=bs),
        'body_font_new': Font(name=fn, size=bs, color=t['body_new_color']),
        'body_font_changed': Font(name=fn, size=bs, color=t['body_changed_color']),

        'idx_font': Font(name=fn, size=max(bs - 1, 8), color=t['title_color']),

        'toc_font': Font(name=fn, size=bs),
        'toc_font_link': Font(name=fn, size=bs, color=t['toc_link_color'], underline='single'),
        'toc_font_new': Font(name=fn, size=bs, color=t['toc_new_color']),
        'toc_font_new_link': Font(name=fn, size=bs, color=t['toc_new_color'], underline='single'),

        'section_font': Font(name=fn, size=bs, bold=True, color=t['section_color']),
        'section_fill': PatternFill(start_color=t['section_fill'], end_color=t['section_fill'], fill_type='solid'),
        'new_section_fill': PatternFill(start_color=t['new_section_fill'], end_color=t['new_section_fill'], fill_type='solid'),

        'unique_fill': PatternFill(start_color=t['unique_fill'], end_color=t['unique_fill'], fill_type='solid'),

        'thin_border': Border(
            left=Side(style=t['border_style'], color=t['border_color']),
            right=Side(style=t['border_style'], color=t['border_color']),
            top=Side(style=t['border_style'], color=t['border_color']),
            bottom=Side(style=t['border_style'], color=t['border_color']),
        ),
        'wrap_alignment': Alignment(wrap_text=True, vertical='center'),
        'center_alignment': Alignment(horizontal='center', vertical='center', wrap_text=True),
        'left_alignment': Alignment(horizontal='left', vertical='center', wrap_text=True),
    }


# ========== 通用数据类型格式化 ==========
def format_data_type(col, db_type='oracle'):
    dtype = (col.get('data_type') or '').upper()
    length = col.get('data_length')
    precision = col.get('data_precision')
    scale = col.get('data_scale')

    varchar_types = {'VARCHAR', 'VARCHAR2', 'CHAR', 'NVARCHAR2', 'NCHAR',
                     'NVARCHAR', 'TINYTEXT', 'TINYBLOB', 'VARBINARY'}
    if dtype in varchar_types:
        return f"{dtype}({length})" if length else dtype

    blob_types = {'TEXT', 'CLOB', 'BLOB', 'LONG', 'NCLOB', 'BFILE',
                  'XMLTYPE', 'MEDIUMTEXT', 'MEDIUMBLOB', 'LONGTEXT',
                  'LONGBLOB', 'JSON', 'JSONB', 'UUID', 'BYTEA'}
    if dtype in blob_types:
        return dtype

    date_types = {'DATE', 'DATETIME', 'TIMESTAMP', 'TIME', 'YEAR',
                  'TIMESTAMPTZ', 'TIMESTAMPLTZ', 'SMALLDATETIME',
                  'INTERVAL DAY TO SECOND', 'INTERVAL YEAR TO MONTH'}
    if dtype in date_types or dtype.startswith('TIMESTAMP'):
        return dtype

    number_types = {'NUMBER', 'DECIMAL', 'NUMERIC', 'DEC'}
    if dtype in number_types:
        if precision is not None:
            if scale is not None and scale > 0:
                return f"{dtype}({precision},{scale})"
            return f"{dtype}({precision})"
        return dtype

    int_types = {'INT', 'INTEGER', 'BIGINT', 'SMALLINT', 'TINYINT',
                 'MEDIUMINT', 'SERIAL', 'BIGSERIAL', 'SMALLSERIAL'}
    if dtype in int_types:
        return dtype

    float_types = {'FLOAT', 'DOUBLE', 'REAL', 'DOUBLE PRECISION', 'BINARY_FLOAT', 'BINARY_DOUBLE'}
    if dtype in float_types:
        if precision is not None:
            return f"{dtype}({precision})"
        return dtype

    bool_types = {'BOOL', 'BOOLEAN', 'BIT'}
    if dtype in bool_types:
        return dtype

    if dtype in ('INTEGER', 'REAL') and db_type == 'sqlite':
        return dtype

    if dtype in ('ENUM', 'SET'):
        return dtype

    if length:
        return f"{dtype}({length})"
    return dtype


def map_nullable(flag):
    if flag is None:
        return ''
    s = str(flag).upper().strip()
    if s in ('N', 'NO', '0', 'FALSE'):
        return 'NN'
    return ''


# ========== 唯一索引列 ==========
def get_unique_index_columns(table_info):
    unique_col_map = table_info.get('unique_column_map', {})
    unique_indexes = table_info.get('unique_indexes', {})
    pk_names = set(n.upper() for n in unique_indexes if n.upper().startswith('PK_'))
    highlight_cols = set()
    for col_name, idx_list in unique_col_map.items():
        for idx_name in idx_list:
            if idx_name.upper() not in pk_names:
                highlight_cols.add(col_name.upper())
                break
    return highlight_cols


# ========== Sheet 名 ==========
def get_sheet_display_name(table_name, db_info, old_info):
    if old_info:
        desc = old_info.get('description', '').strip()
        if desc:
            return desc
    comment = sanitize_text(db_info.get('table_comment', ''))
    return comment or table_name


# ========== 写一张表 Sheet ==========
def write_table_sheet(ws, table_name, db_info, old_info, today_str,
                      unique_highlight_cols, has_old_doc, db_type, t, s):
    is_new = (old_info is None) and has_old_doc
    db_cols = db_info.get('columns', [])
    table_comment = sanitize_text(db_info.get('table_comment', ''))

    old_col_map = {}
    if old_info and old_info.get('columns'):
        for oc in old_info['columns']:
            cname = oc.get('column_name', '').upper()
            if cname:
                old_col_map[cname] = oc

    business = old_info.get('business', '未分类') if old_info else '未分类'
    chinese_name = old_info.get('description', '') if old_info else ''
    doc_date = old_info.get('doc_date', '') if old_info else ''
    index_sql = sanitize_text(old_info.get('index_sql', '')) if old_info else ''

    if not chinese_name and table_comment:
        chinese_name = table_comment
    if is_new:
        chinese_name = '[新增] ' + (chinese_name or table_comment or '')

    border = s['thin_border']
    left_align = s['left_alignment']
    center_align = s['center_alignment']

    # Row 1: Title (A1:G1 merged) + index info (H1)
    ws.merge_cells('A1:G1')
    h1_cell = ws.cell(row=1, column=1, value=f'{table_name} 表结构')
    h1_cell.font = s['title_font_new'] if is_new else s['title_font']
    h1_cell.fill = s['title_fill']
    h1_cell.alignment = left_align
    for c in range(2, 8):
        ws.cell(row=1, column=c).fill = s['title_fill']
    ws.row_dimensions[1].height = t['title_row_height']

    idx_text = f'索引：{index_sql}' if index_sql else '索引：'
    idx_cell = ws.cell(row=1, column=8, value=idx_text)
    idx_cell.font = s['idx_font']
    idx_cell.fill = s['title_fill']
    idx_cell.alignment = left_align
    idx_cell.border = border

    # Row 2: Table info
    db_label = f'{db_type.upper()}表名' if db_type != 'oracle' else 'TABLE_NAME'
    info_data = ['', '', f'{db_label}: {table_name}', '', f'业务领域: {business}',
                 f'日期: {today_str}', f'文档日期: {doc_date}', '']
    for c, val in enumerate(info_data, 1):
        cell = ws.cell(row=2, column=c, value=val)
        cell.font = s['info_font']
        cell.fill = s['info_fill']
        cell.border = border
        cell.alignment = left_align
    ws.row_dimensions[2].height = t['info_row_height']

    # Row 3: Description
    desc_text = chinese_name or f'表: {table_name}'
    if table_comment:
        desc_text += f'  ({table_comment})'
    ws.merge_cells('A3:H3')
    d3 = ws.cell(row=3, column=1, value=f'描述: {desc_text}')
    d3.font = s['desc_font']
    d3.fill = s['desc_fill']
    d3.alignment = left_align
    for c in range(2, 9):
        ws.cell(row=3, column=c).fill = s['desc_fill']
    ws.row_dimensions[3].height = t['desc_row_height']

    # Row 4: Data composition
    col_count = len(db_cols)
    pk_cols = db_info.get('primary_keys', [])
    pk_names_str = ', '.join(p.get('column_name', '') for p in pk_cols) if pk_cols else '无'
    ws.merge_cells('A4:H4')
    d4 = ws.cell(row=4, column=1, value=f'数据组成: 共{col_count}个字段, 主键: {pk_names_str}')
    d4.font = s['desc_font']
    d4.fill = s['desc_fill']
    d4.alignment = left_align
    for c in range(2, 9):
        ws.cell(row=4, column=c).fill = s['desc_fill']
    ws.row_dimensions[4].height = t['desc_row_height']

    # Row 5: Column headers
    headers = ['序号', '名称', '数据类型', '中文名称', '缺省值', '是否可空', '注释', '']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=5, column=c, value=h)
        cell.font = s['header_font']
        cell.fill = s['header_fill']
        cell.alignment = center_align
        cell.border = border

    # Row 6+: Columns
    data_start_row = 6
    for idx, col in enumerate(db_cols, 1):
        row = data_start_row + idx - 1
        col_name = col.get('column_name', '')
        col_name_upper = col_name.upper()

        data_type = format_data_type(col, db_type)
        nullable_display = map_nullable(col.get('nullable'))
        default_val = sanitize_text(col.get('data_default', ''))

        col_comment = sanitize_text(col.get('column_comment', ''))
        if col_name_upper in old_col_map:
            old_comment = old_col_map[col_name_upper].get('comment', '')
            if old_comment and not col_comment:
                col_comment = old_comment

        chinese = ''
        if col_name_upper in old_col_map:
            chinese = old_col_map[col_name_upper].get('chinese_name', '')
        if not chinese:
            chinese = col_comment

        is_field_changed = False
        if col_name_upper in old_col_map:
            old_type = old_col_map[col_name_upper].get('data_type', '')
            if old_type and old_type.upper() != data_type.upper():
                old_type_clean = old_type.replace(' ', '')
                new_type_clean = data_type.replace(' ', '')
                if old_type_clean.split('(')[0].upper() != new_type_clean.split('(')[0].upper():
                    is_field_changed = True
                    data_type = f"[旧:{old_type}] {data_type}"

        is_unique_col = col_name_upper in unique_highlight_cols
        final_comment = col_comment

        row_data = [str(idx), col_name, data_type, chinese, default_val,
                    nullable_display, final_comment, '']

        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=row, column=c, value=val)
            cell.border = border
            cell.alignment = left_align
            if is_new:
                cell.font = s['body_font_new']
            elif is_field_changed and c == 3:
                cell.font = s['body_font_changed']
            else:
                cell.font = s['body_font']
            if is_unique_col:
                cell.fill = s['unique_fill']

    # 列宽
    for col_letter, width in t['col_widths'].items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = ws.cell(row=data_start_row + 1, column=1)


# ========== 写表目录 ==========
def write_toc_sheet(ws, toc_sections, today_str, has_old_doc, db_type, t, s):
    type_label = {'oracle': 'Oracle', 'mysql': 'MySQL', 'postgresql': 'PostgreSQL',
                  'sqlite': 'SQLite'}.get(db_type, 'DB')
    headers = ['序号', '业务模块', '表名称', '表描述', '字段数', '状态', f'{type_label}表注释', '']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = s['header_font']
        cell.fill = s['header_fill']
        cell.alignment = s['center_alignment']
        cell.border = s['thin_border']

    border = s['thin_border']
    left_align = s['left_alignment']

    row = 2
    seq = 1
    for section_title, section_items in toc_sections:
        if not section_items:
            continue
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        is_new_section = ('新增' in section_title or '全部' in section_title)
        section_fill = s['new_section_fill'] if is_new_section else s['section_fill']

        section_cell = ws.cell(row=row, column=1, value=section_title)
        section_cell.font = s['section_font']
        section_cell.fill = section_fill
        section_cell.alignment = left_align
        section_cell.border = border
        for c in range(2, 9):
            ws.cell(row=row, column=c).fill = section_fill
            ws.cell(row=row, column=c).border = border
        row += 1

        for item in section_items:
            row_data = [
                seq, item['business'], item['table_name'], item['description'],
                item['col_count'], item['status'], item['oracle_comment'], ''
            ]
            for c, val in enumerate(row_data, 1):
                cell = ws.cell(row=row, column=c, value=val)
                cell.border = border
                cell.alignment = left_align
                if item['status'] == '新增' and has_old_doc:
                    cell.font = s['toc_font_new']
                else:
                    cell.font = s['toc_font']

            link_cell = ws.cell(row=row, column=3)
            sheet_name = item['sheet_name']
            escaped = sheet_name.replace("'", "''")
            link_location = f"'{escaped}'!A1"
            link_cell.hyperlink = Hyperlink(ref=link_cell.coordinate, location=link_location)
            if item['status'] == '新增' and has_old_doc:
                link_cell.font = s['toc_font_new_link']
            else:
                link_cell.font = s['toc_font_link']

            row += 1
            seq += 1

    for col_letter, width in t['toc_col_widths'].items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = 'A2'


# ========== 主流程 ==========
def generate(meta_path, old_doc_path, output_file, has_old_doc=True, template_name='classic', templates=None):
    if templates is None:
        templates = load_templates()

    t = templates.get(template_name)
    if t is None:
        print(f"错误: 模板 '{template_name}' 不存在。可用模板: {', '.join(templates.keys())}")
        sys.exit(1)

    s = build_styles(t)
    today_str = datetime.now().strftime('%Y-%m-%d')

    print(f"使用模板: {t['name']} ({template_name})")

    print("加载数据...")
    with open(meta_path, 'r', encoding='utf-8') as f:
        meta_data = json.load(f)
    db_tables = meta_data['tables']
    db_type = meta_data.get('stats', {}).get('db_type', 'oracle')

    old_table_details = {}
    if old_doc_path and os.path.exists(old_doc_path):
        with open(old_doc_path, 'r', encoding='utf-8') as f:
            old_data = json.load(f)
        old_table_details = old_data.get('table_details', {})

    # 业务模块映射
    business_map = {}
    old_table_names = set()
    for name, info in old_table_details.items():
        biz = info.get('business', '未分类')
        if biz and biz != '未分类':
            business_map[name.upper()] = biz
        old_table_names.add(name.upper())

    # 分组排序
    existing_tables = []
    new_tables = []
    for table_name in db_tables.keys():
        if table_name.upper() in old_table_names:
            existing_tables.append(table_name)
        else:
            new_tables.append(table_name)

    existing_tables.sort(key=lambda t_name: (business_map.get(t_name.upper(), 'ZZZ_未分类'), t_name.upper()))
    new_tables.sort(key=lambda t_name: t_name.upper())
    sorted_tables = existing_tables + new_tables

    if has_old_doc:
        print(f"表总数: {len(sorted_tables)} (已有{len(existing_tables)}, 新增{len(new_tables)})")
    else:
        print(f"表总数: {len(sorted_tables)} (无旧文档，全新生成)")

    wb = Workbook()

    # 收集表目录
    toc_existing = []
    toc_new = []
    sheet_name_map = {}

    # 先分配 Sheet 名
    used_sheet_names = set()
    for table_name in sorted_tables:
        db_info = db_tables[table_name]
        old_info = old_table_details.get(table_name.upper(), None)
        display_name = get_sheet_display_name(table_name, db_info, old_info)
        safe_name = sanitize_sheet_name(display_name)

        if safe_name in used_sheet_names:
            t_suffix = f"_{table_name}"
            max_len = 31 - len(t_suffix)
            safe_name = sanitize_sheet_name(display_name[:max_len]) + t_suffix
        used_sheet_names.add(safe_name)
        sheet_name_map[table_name] = safe_name

    # 生成各表 Sheet
    print("生成表结构Sheet...")
    for i, table_name in enumerate(sorted_tables):
        if (i + 1) % 100 == 0 or i == 0:
            pct = int((i+1)/len(sorted_tables)*100) if sorted_tables else 100
            print(f"  进度: {i+1}/{len(sorted_tables)} ({pct}%)")

        db_info = db_tables[table_name]
        old_info = old_table_details.get(table_name.upper(), None)
        sheet_name = sheet_name_map[table_name]
        display_name = get_sheet_display_name(table_name, db_info, old_info)
        unique_highlight_cols = get_unique_index_columns(db_info)

        ws = wb.create_sheet(title=sheet_name)
        write_table_sheet(ws, table_name, db_info, old_info, today_str,
                          unique_highlight_cols, has_old_doc, db_type, t, s)

        is_new = old_info is None
        business = old_info.get('business', '未分类') if old_info else '未分类'
        description = old_info.get('description', '') if old_info else ''
        col_count = len(db_info.get('columns', []))
        oracle_comment = sanitize_text(db_info.get('table_comment', ''))

        item = {
            'table_name': table_name,
            'sheet_name': sheet_name,
            'display_name': display_name,
            'business': business,
            'description': description,
            'col_count': col_count,
            'oracle_comment': oracle_comment if oracle_comment != description else '',
            'status': ('新增' if is_new else '已有') if has_old_doc else '—',
        }

        if is_new:
            toc_new.append(item)
        else:
            toc_existing.append(item)

    # 生成表目录
    print("写入表目录...")
    ws_toc = wb.active
    ws_toc.title = '表目录'

    from collections import OrderedDict
    existing_by_biz = OrderedDict()
    for item in toc_existing:
        biz = item['business'] or '未分类'
        existing_by_biz.setdefault(biz, []).append(item)

    toc_sections = []
    for biz in sorted(existing_by_biz.keys()):
        toc_sections.append((f"【{biz}】（已有表）", existing_by_biz[biz]))
    if toc_new:
        if has_old_doc:
            toc_sections.append((f"【未分类】（新增表 · 共{len(toc_new)}张）", toc_new))
        else:
            toc_sections.append((f"【全部表】（共{len(toc_new)}张）", toc_new))

    write_toc_sheet(ws_toc, toc_sections, today_str, has_old_doc, db_type, t, s)

    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']

    wb.save(output_file)
    file_size_mb = os.path.getsize(output_file) / 1024 / 1024
    print(f"\n{'='*60}")
    print(f"生成完成！输出: {output_file}")
    print(f"文件大小: {file_size_mb:.2f} MB")
    print(f"Sheet数量: {len(wb.sheetnames)}")
    print(f"数据库类型: {db_type.upper()}")
    print(f"模板: {t['name']} ({template_name})")
    print(f"{'='*60}")

    print("\n业务模块分布:")
    for biz in sorted(existing_by_biz.keys()):
        items = existing_by_biz[biz]
        print(f"  {biz}: {len(items)}张")
    if toc_new:
        label = "未分类（新增）" if has_old_doc else "全部表"
        print(f"  {label}: {len(toc_new)}张")
    print(f"  (共 {len(sorted_tables)} 张表)")


def main():
    parser = argparse.ArgumentParser(description="数据库表结构文档生成器 (Oracle/MySQL/PostgreSQL/SQLite)")

    parser.add_argument("-m", "--metadata", help="元数据 JSON 文件路径")
    parser.add_argument("--conn", help="连接字符串 (如 oracle://user/pass@host:port/service)")
    parser.add_argument("--db-type", choices=['oracle', 'mysql', 'postgresql', 'sqlite'], help="数据库类型")
    parser.add_argument("-u", "--user", help="数据库用户名")
    parser.add_argument("-p", "--password", help="数据库密码")
    parser.add_argument("-H", "--host", help="数据库主机")
    parser.add_argument("-P", "--port", type=int, help="端口")
    parser.add_argument("-D", "--database", help="数据库名或文件路径")
    parser.add_argument("-s", "--service", help="Oracle 服务名/SID")
    parser.add_argument("--schema", default='public', help="PostgreSQL schema (默认 public)")

    parser.add_argument("-d", "--old-doc", help="旧表结构 Excel 或 JSON 路径")
    parser.add_argument("-o", "--output", default="表结构文档.xlsx", help="输出 Excel 路径")
    parser.add_argument("-t", "--template", default='classic',
                        help="Excel 模板风格 (如 classic/minimal/dark/fresh，默认 classic)。使用 --list-templates 查看全部可用模板")
    parser.add_argument("--list-templates", action='store_true',
                        help="列出所有可用模板后退出")

    args = parser.parse_args()

    # 列出模板
    if args.list_templates:
        templates = load_templates()
        print("可用模板:")
        print(f"{'模板名':<15} {'显示名称':<20} {'表头色':<10} {'字体':<12} {'字号'}")
        print("-" * 70)
        for tname, cfg in templates.items():
            print(f"  {tname:<13} {cfg['name']:<20} #{cfg.get('header_fill',''):<8} "
                  f"{cfg.get('font_name',''):<12} {cfg.get('body_size','')}")
        print(f"\n模板文件目录: {os.path.abspath(_get_templates_dir())}")
        print("添加新模板: 在该目录下放入 .json 文件，文件名即模板名")
        sys.exit(0)

    meta_path = args.metadata

    # 加载模板
    templates = load_templates()

    # 模式二：连库提取
    if meta_path is None and (args.conn or (args.user and args.host) or
                              (args.database and args.db_type == 'sqlite')):
        from extract_metadata import parse_conn_string, extract

        if args.conn:
            config = parse_conn_string(args.conn)
        elif args.db_type == 'sqlite' and args.database:
            config = {'db_type': 'sqlite', 'database': args.database}
        elif args.user and args.host:
            db_type = args.db_type or 'oracle'
            default_port = {'oracle': 1521, 'mysql': 3306, 'postgresql': 5432}.get(db_type, 1521)
            config = {
                'db_type': db_type,
                'user': args.user,
                'password': args.password or '',
                'host': args.host,
                'port': args.port or default_port,
                'database': args.database or '',
                'service_name': args.service or args.database or '',
            }
            if db_type == 'postgresql' and args.schema:
                config['schema'] = args.schema
        else:
            parser.print_help()
            sys.exit(1)

        meta_path = os.path.join(os.path.dirname(args.output) or '.',
                                 os.path.splitext(os.path.basename(args.output))[0] + '_meta.json')
        extract(config, meta_path)

    if meta_path is None:
        parser.print_help()
        print("\n示例:")
        print("  python generate_doc.py --conn oracle://user/pass@host:1521/service -o 输出.xlsx")
        print("  python generate_doc.py --conn mysql://user/pass@host:3306/dbname -o 输出.xlsx")
        print("  python generate_doc.py --conn postgresql://user/pass@host:5432/dbname -o 输出.xlsx")
        print("  python generate_doc.py --conn sqlite:///path/to/file.db -o 输出.xlsx")
        print("  python generate_doc.py -m meta.json -d old.xls -o 输出.xlsx")
        print("  python generate_doc.py -m meta.json -o 输出.xlsx --template fresh")
        print("  python generate_doc.py --list-templates  # 查看所有可用模板")
        sys.exit(1)

    # 解析旧文档（如果提供的是 .xls）
    old_doc_path = args.old_doc
    if old_doc_path and old_doc_path.endswith('.xls') and not old_doc_path.endswith('.json'):
        from parse_old_doc import parse
        parsed_path = os.path.join(os.path.dirname(args.output) or '.',
                                   os.path.splitext(os.path.basename(args.output))[0] + '_old.json')
        parse(old_doc_path, parsed_path)
        old_doc_path = parsed_path

    generate(meta_path, old_doc_path, args.output,
             has_old_doc=(old_doc_path is not None),
             template_name=args.template,
             templates=templates)


if __name__ == "__main__":
    main()
