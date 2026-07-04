#!/usr/bin/env python3
"""
统一数据库元数据提取工具，支持 Oracle / MySQL / PostgreSQL / SQLite。

用法:
    # 自动检测数据库类型（推荐）
    python extract_metadata.py "oracle://user/pass@host:port/service" -o meta.json
    python extract_metadata.py "mysql://user/pass@host:port/dbname" -o meta.json
    python extract_metadata.py "postgresql://user/pass@host:port/dbname" -o meta.json
    python extract_metadata.py "sqlite:///path/to/file.db" -o meta.json

    # 指定数据库类型
    python extract_metadata.py --db-type mysql -u user -p pass -H host -P 3306 -D dbname -o meta.json

    # Oracle 兼容旧格式（无协议前缀）
    python extract_metadata.py "user/pass@host:port/service" -o meta.json
"""

import json
import argparse
import os
import sys
import re

# ============================================================
# 连接字符串解析
# ============================================================

DB_TYPE_ALIASES = {
    'oracle': 'oracle', 'ora': 'oracle',
    'mysql': 'mysql', 'mariadb': 'mysql',
    'postgresql': 'postgresql', 'postgres': 'postgresql', 'pg': 'postgresql',
    'sqlite': 'sqlite', 'sqlite3': 'sqlite',
}


def parse_conn_string(conn_str):
    """解析连接字符串，支持带协议前缀和不带前缀两种格式。

    返回: {'db_type': 'oracle'|'mysql'|'postgresql'|'sqlite', ...params}
    """
    conn_str = conn_str.strip()

    # 带协议前缀: dbtype://...
    m = re.match(r'^(\w+)://(.+)$', conn_str)
    if m:
        db_type_raw = m.group(1).lower()
        db_type = DB_TYPE_ALIASES.get(db_type_raw)
        if not db_type:
            print(f"ERROR: 不支持的数据库类型 '{db_type_raw}'，支持: oracle, mysql, postgresql, sqlite", file=sys.stderr)
            sys.exit(1)
        rest = m.group(2)

        if db_type == 'sqlite':
            # sqlite:///relative.db → relative.db
            # sqlite:////abs/path.db → /abs/path.db
            # sqlite:///D:/data.db → D:/data.db (Windows)
            db_path = rest
            if db_path.startswith('/'):
                db_path = db_path[1:]
            return {'db_type': 'sqlite', 'database': db_path}

        return _parse_user_pass_host(rest, db_type)

    # 不带前缀: user/pass@host:port/service (默认 Oracle)
    if '@' in conn_str and '/' in conn_str.split('@')[0]:
        return _parse_user_pass_host(conn_str, 'oracle')

    # 可能是 SQLite 文件路径
    if conn_str.endswith('.db') or conn_str.endswith('.sqlite') or conn_str.endswith('.sqlite3'):
        return {'db_type': 'sqlite', 'database': conn_str}

    print(f"ERROR: 无法解析连接字符串: {conn_str}", file=sys.stderr)
    print("支持格式:", file=sys.stderr)
    print("  oracle://user/pass@host:port/service", file=sys.stderr)
    print("  mysql://user/pass@host:port/dbname", file=sys.stderr)
    print("  postgresql://user/pass@host:port/dbname", file=sys.stderr)
    print("  sqlite:///path/to/file.db", file=sys.stderr)
    sys.exit(1)


def _parse_user_pass_host(rest, db_type):
    """解析 user/pass@host:port/database 格式"""
    user_pass, _, host_port_db = rest.partition('@')
    user, _, password = user_pass.partition('/')
    host, _, port_db = host_port_db.partition(':')
    port_str, _, database = port_db.partition('/')

    default_port = {'oracle': 1521, 'mysql': 3306, 'postgresql': 5432}.get(db_type, 1521)

    return {
        'db_type': db_type,
        'user': user,
        'password': password,
        'host': host,
        'port': int(port_str) if port_str else default_port,
        'database': database if database else (port_str if db_type != 'oracle' else ''),
        'service_name': database if database else port_str,  # Oracle 用
    }


# ============================================================
# Oracle 提取
# ============================================================

def extract_oracle(config, output_file):
    import oracledb
    oracledb.defaults.fetch_lobs = False

    user = config['user']
    password = config['password']
    host = config['host']
    port = config['port']
    service = config.get('service_name') or config.get('database') or ''

    print(f"目标: Oracle — {user}@{host}:{port}/{service}")

    conn = oracledb.connect(user=user, password=password, host=host, port=port, service_name=service)
    cursor = conn.cursor()
    tables = {}

    # 表 + 注释
    print("[1/5] 获取表列表及注释...")
    cursor.execute("""
        SELECT t.TABLE_NAME, c.COMMENTS
        FROM USER_TABLES t
        LEFT JOIN USER_TAB_COMMENTS c ON t.TABLE_NAME = c.TABLE_NAME
        WHERE t.TABLE_NAME NOT LIKE 'BIN$%'
        ORDER BY t.TABLE_NAME
    """)
    for row in cursor:
        tables[row[0]] = {"table_comment": row[1] or ""}
    print(f"  {len(tables)} 张表")

    # 字段
    print("[2/5] 获取字段信息...")
    cursor.execute("""
        SELECT c.TABLE_NAME, c.COLUMN_ID, c.COLUMN_NAME,
               c.DATA_TYPE, c.DATA_LENGTH, c.DATA_PRECISION, c.DATA_SCALE,
               c.NULLABLE, c.DATA_DEFAULT,
               cm.COMMENTS
        FROM USER_TAB_COLUMNS c
        LEFT JOIN USER_COL_COMMENTS cm
            ON c.TABLE_NAME = cm.TABLE_NAME AND c.COLUMN_NAME = cm.COLUMN_NAME
        WHERE c.TABLE_NAME NOT LIKE 'BIN$%'
        ORDER BY c.TABLE_NAME, c.COLUMN_ID
    """)
    col_count = 0
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            tables[tn] = {"table_comment": ""}
        tables[tn].setdefault("columns", []).append({
            "column_id": row[1],
            "column_name": row[2],
            "data_type": row[3] or "",
            "data_length": row[4],
            "data_precision": row[5],
            "data_scale": row[6],
            "nullable": row[7] or "Y",
            "data_default": str(row[8]).strip() if row[8] else "",
            "column_comment": row[9] or "",
        })
        col_count += 1
    print(f"  {col_count} 个字段")

    # 主键 + 外键
    print("[3/5] 获取约束信息...")
    pk_count = 0
    fk_count = 0
    cursor.execute("""
        SELECT cc.TABLE_NAME, cc.COLUMN_NAME, cc.POSITION,
               con.CONSTRAINT_NAME, con.CONSTRAINT_TYPE, con.R_CONSTRAINT_NAME,
               (SELECT rcc.TABLE_NAME FROM USER_CONS_COLUMNS rcc
                WHERE rcc.CONSTRAINT_NAME = con.R_CONSTRAINT_NAME AND ROWNUM = 1) AS REF_TABLE,
               (SELECT rcc.COLUMN_NAME FROM USER_CONS_COLUMNS rcc
                WHERE rcc.CONSTRAINT_NAME = con.R_CONSTRAINT_NAME AND ROWNUM = 1) AS REF_COLUMN
        FROM USER_CONS_COLUMNS cc
        JOIN USER_CONSTRAINTS con
            ON cc.CONSTRAINT_NAME = con.CONSTRAINT_NAME
            AND cc.TABLE_NAME = con.TABLE_NAME
        WHERE con.CONSTRAINT_TYPE IN ('P', 'R')
        ORDER BY cc.TABLE_NAME, con.CONSTRAINT_TYPE, cc.POSITION
    """)
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            continue
        if row[4] == 'P':
            tables[tn].setdefault("primary_keys", []).append({
                "column_name": row[1], "position": row[2], "constraint_name": row[3],
            })
            pk_count += 1
        else:
            tables[tn].setdefault("foreign_keys", []).append({
                "column_name": row[1], "position": row[2], "constraint_name": row[3],
                "ref_table": row[6] or "", "ref_column": row[7] or "",
            })
            fk_count += 1
    print(f"  主键: {pk_count}, 外键: {fk_count}")

    # 索引
    print("[4/5] 获取索引信息...")
    cursor.execute("""
        SELECT i.TABLE_NAME, i.INDEX_NAME, i.UNIQUENESS,
               ic.COLUMN_NAME, ic.COLUMN_POSITION
        FROM USER_INDEXES i
        JOIN USER_IND_COLUMNS ic
            ON i.INDEX_NAME = ic.INDEX_NAME AND i.TABLE_NAME = ic.TABLE_NAME
        WHERE i.TABLE_NAME NOT LIKE 'BIN$%'
        ORDER BY i.TABLE_NAME, i.INDEX_NAME, ic.COLUMN_POSITION
    """)
    idx_count = 0
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            continue
        tables[tn].setdefault("indexes", {})
        idx_name = row[1]
        if idx_name not in tables[tn]["indexes"]:
            tables[tn]["indexes"][idx_name] = {"uniqueness": row[2], "columns": []}
            idx_count += 1
        tables[tn]["indexes"][idx_name]["columns"].append({
            "column_name": row[3], "position": row[4],
        })
    print(f"  {idx_count} 个索引")

    cursor.close()
    conn.close()

    _build_unique_maps(tables)
    stats = _make_stats(tables, col_count, pk_count, fk_count, idx_count, config, 'oracle')
    _save(tables, stats, output_file)


# ============================================================
# MySQL 提取
# ============================================================

def extract_mysql(config, output_file):
    import pymysql
    conn = pymysql.connect(
        host=config['host'], port=config['port'],
        user=config['user'], password=config['password'],
        database=config['database'], charset='utf8mb4',
    )
    cursor = conn.cursor()
    db_name = config['database']
    print(f"目标: MySQL — {config['user']}@{config['host']}:{config['port']}/{db_name}")

    tables = {}

    # 表 + 注释
    print("[1/5] 获取表列表及注释...")
    cursor.execute("""
        SELECT TABLE_NAME, TABLE_COMMENT
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s AND TABLE_TYPE = 'BASE TABLE'
        ORDER BY TABLE_NAME
    """, (db_name,))
    for row in cursor:
        tables[row[0]] = {"table_comment": row[1] or ""}
    print(f"  {len(tables)} 张表")

    # 字段
    print("[2/5] 获取字段信息...")
    cursor.execute("""
        SELECT TABLE_NAME, ORDINAL_POSITION, COLUMN_NAME,
               DATA_TYPE, CHARACTER_MAXIMUM_LENGTH, NUMERIC_PRECISION, NUMERIC_SCALE,
               IS_NULLABLE, COLUMN_DEFAULT, COLUMN_COMMENT, COLUMN_KEY
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME, ORDINAL_POSITION
    """, (db_name,))
    col_count = 0
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            tables[tn] = {"table_comment": ""}
        nullable = 'N' if row[7] == 'NO' else 'Y'
        tables[tn].setdefault("columns", []).append({
            "column_id": row[1],
            "column_name": row[2],
            "data_type": (row[3] or "").upper(),
            "data_length": row[4],
            "data_precision": row[5],
            "data_scale": row[6],
            "nullable": nullable,
            "data_default": str(row[8]).strip() if row[8] is not None else "",
            "column_comment": row[9] or "",
            "column_key": row[10] or "",
        })
        col_count += 1
    print(f"  {col_count} 个字段")

    # 主键 + 外键
    print("[3/5] 获取约束信息...")
    pk_count = 0
    fk_count = 0
    cursor.execute("""
        SELECT TABLE_NAME, COLUMN_NAME, CONSTRAINT_NAME,
               REFERENCED_TABLE_NAME, REFERENCED_COLUMN_NAME, ORDINAL_POSITION
        FROM information_schema.KEY_COLUMN_USAGE
        WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME, ORDINAL_POSITION
    """, (db_name,))
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            continue
        if row[3]:  # 有引用表 → 外键
            tables[tn].setdefault("foreign_keys", []).append({
                "column_name": row[1], "constraint_name": row[2],
                "ref_table": row[3] or "", "ref_column": row[4] or "", "position": row[5],
            })
            fk_count += 1
        else:
            # 通过 COLUMN_KEY='PRI' 判断主键更准确
            pass
    # 用 COLUMN_KEY 识别主键
    for tn, info in tables.items():
        pk_cols = []
        for col in info.get("columns", []):
            if col.get("column_key") == 'PRI':
                pk_cols.append({"column_name": col["column_name"], "constraint_name": "PRIMARY"})
        if pk_cols:
            info["primary_keys"] = pk_cols
            pk_count += len(pk_cols)
    print(f"  主键: {pk_count}, 外键: {fk_count}")

    # 索引
    print("[4/5] 获取索引信息...")
    cursor.execute("""
        SELECT TABLE_NAME, INDEX_NAME, NON_UNIQUE,
               COLUMN_NAME, SEQ_IN_INDEX
        FROM information_schema.STATISTICS
        WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME, INDEX_NAME, SEQ_IN_INDEX
    """, (db_name,))
    idx_count = 0
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            continue
        tables[tn].setdefault("indexes", {})
        idx_name = row[1]
        if idx_name not in tables[tn]["indexes"]:
            tables[tn]["indexes"][idx_name] = {
                "uniqueness": "UNIQUE" if row[2] == 0 else "NONUNIQUE",
                "columns": [],
            }
            idx_count += 1
        tables[tn]["indexes"][idx_name]["columns"].append({
            "column_name": row[3], "position": row[4],
        })
    print(f"  {idx_count} 个索引")

    cursor.close()
    conn.close()

    _build_unique_maps(tables)
    stats = _make_stats(tables, col_count, pk_count, fk_count, idx_count, config, 'mysql')
    _save(tables, stats, output_file)


# ============================================================
# PostgreSQL 提取
# ============================================================

def extract_postgresql(config, output_file):
    import psycopg2
    conn = psycopg2.connect(
        host=config['host'], port=config['port'],
        user=config['user'], password=config['password'],
        dbname=config['database'],
    )
    cursor = conn.cursor()
    schema = config.get('schema', 'public')
    print(f"目标: PostgreSQL — {config['user']}@{config['host']}:{config['port']}/{config['database']} (schema={schema})")

    tables = {}

    # 表 + 注释
    print("[1/5] 获取表列表及注释...")
    cursor.execute("""
        SELECT t.table_name,
               COALESCE(obj_description(c.oid), '') as table_comment
        FROM information_schema.tables t
        LEFT JOIN pg_class c ON c.relname = t.table_name
        LEFT JOIN pg_namespace n ON n.oid = c.relnamespace
        WHERE t.table_schema = %s AND t.table_type = 'BASE TABLE'
          AND n.nspname = %s
        ORDER BY t.table_name
    """, (schema, schema))
    for row in cursor:
        tables[row[0]] = {"table_comment": row[1] or ""}
    print(f"  {len(tables)} 张表")

    # 字段
    print("[2/5] 获取字段信息...")
    cursor.execute("""
        SELECT table_name, ordinal_position, column_name,
               data_type, character_maximum_length, numeric_precision, numeric_scale,
               is_nullable, column_default,
               col_description(
                   (quote_ident(table_schema) || '.' || quote_ident(table_name))::regclass,
                   ordinal_position
               ) as column_comment
        FROM information_schema.columns
        WHERE table_schema = %s
        ORDER BY table_name, ordinal_position
    """, (schema,))
    col_count = 0
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            tables[tn] = {"table_comment": ""}
        nullable = 'N' if row[7] == 'NO' else 'Y'
        default_val = str(row[8]).strip() if row[8] else ""
        # PostgreSQL 默认值可能带 ::type 后缀，清理一下
        default_val = re.sub(r'::[\w\s]+$', '', default_val).strip("'")
        tables[tn].setdefault("columns", []).append({
            "column_id": row[1],
            "column_name": row[2],
            "data_type": (row[3] or "").upper(),
            "data_length": row[4],
            "data_precision": row[5],
            "data_scale": row[6],
            "nullable": nullable,
            "data_default": default_val,
            "column_comment": row[9] or "",
        })
        col_count += 1
    print(f"  {col_count} 个字段")

    # 主键 + 外键 (pg_constraint)
    print("[3/5] 获取约束信息...")
    pk_count = 0
    fk_count = 0
    cursor.execute("""
        SELECT
            con.conrelid::regclass::text AS table_name,
            con.conname AS constraint_name,
            con.contype,
            a.attname AS column_name,
            af.attname AS ref_column,
            conf.relname AS ref_table
        FROM pg_constraint con
        JOIN pg_class rel ON rel.oid = con.conrelid
        JOIN pg_namespace n ON n.oid = rel.relnamespace
        LEFT JOIN pg_class frel ON frel.oid = con.confrelid
        LEFT JOIN LATERAL unnest(con.conkey) WITH ORDINALITY AS k(attnum, pos) ON true
        LEFT JOIN pg_attribute a ON a.attrelid = con.conrelid AND a.attnum = k.attnum
        LEFT JOIN LATERAL unnest(con.confkey) WITH ORDINALITY AS fk(attnum, fpos) ON fk.fpos = k.pos
        LEFT JOIN pg_attribute af ON af.attrelid = con.confrelid AND af.attnum = fk.attnum
        WHERE n.nspname = %s AND con.contype IN ('p', 'f')
        ORDER BY table_name, con.contype, k.pos
    """, (schema,))
    for row in cursor:
        tn_full = row[0]
        tn = tn_full.split('.')[-1] if '.' in tn_full else tn_full
        if tn not in tables:
            continue
        if row[2] == 'p':
            tables[tn].setdefault("primary_keys", []).append({
                "column_name": row[3], "constraint_name": row[1], "position": 0,
            })
            pk_count += 1
        elif row[2] == 'f':
            tables[tn].setdefault("foreign_keys", []).append({
                "column_name": row[3], "constraint_name": row[1],
                "ref_table": row[5] or "", "ref_column": row[4] or "", "position": 0,
            })
            fk_count += 1
    print(f"  主键: {pk_count}, 外键: {fk_count}")

    # 索引 (pg_indexes)
    print("[4/5] 获取索引信息...")
    cursor.execute("""
        SELECT tablename, indexname, indexdef
        FROM pg_indexes
        WHERE schemaname = %s
        ORDER BY tablename, indexname
    """, (schema,))
    idx_count = 0
    for row in cursor:
        tn = row[0]
        if tn not in tables:
            continue
        idx_name = row[1]
        idx_def = row[2] or ""
        is_unique = "UNIQUE" in idx_def.upper()
        # 从 indexdef 提取列名: CREATE [UNIQUE] INDEX name ON table (col1, col2)
        m = re.search(r'\((.+)\)', idx_def)
        col_str = m.group(1) if m else ""
        col_names = [c.strip().strip('"') for c in col_str.split(',')] if col_str else []
        tables[tn].setdefault("indexes", {})
        if idx_name not in tables[tn]["indexes"]:
            tables[tn]["indexes"][idx_name] = {
                "uniqueness": "UNIQUE" if is_unique else "NONUNIQUE",
                "columns": [{"column_name": cn, "position": i+1} for i, cn in enumerate(col_names)],
            }
            idx_count += 1
    print(f"  {idx_count} 个索引")

    cursor.close()
    conn.close()

    _build_unique_maps(tables)
    stats = _make_stats(tables, col_count, pk_count, fk_count, idx_count, config, 'postgresql')
    _save(tables, stats, output_file)


# ============================================================
# SQLite 提取
# ============================================================

def extract_sqlite(config, output_file):
    import sqlite3
    db_path = config['database']
    print(f"目标: SQLite — {db_path}")

    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    tables = {}

    # 表列表
    print("[1/5] 获取表列表...")
    cursor.execute("""
        SELECT name, sql FROM sqlite_master
        WHERE type='table' AND name NOT LIKE 'sqlite_%'
        ORDER BY name
    """)
    table_list = [(row['name'], row['sql'] or '') for row in cursor.fetchall()]
    for tn, create_sql in table_list:
        tables[tn] = {"table_comment": "", "create_sql": create_sql}
    print(f"  {len(tables)} 张表")

    # 字段 + 主键 (PRAGMA table_info)
    print("[2/5] 获取字段信息...")
    col_count = 0
    pk_count = 0
    for tn in tables:
        cursor.execute(f'PRAGMA table_info("{tn}")')
        cols = cursor.fetchall()
        for c in cols:
            col_name = c['name']
            col_type = (c['type'] or '').upper()
            # 解析类型: VARCHAR(255) → type=VARCHAR, length=255
            base_type, length, precision, scale = _parse_sqlite_type(col_type)
            nullable = 'N' if c['notnull'] else 'Y'
            default_val = str(c['dflt_value']).strip() if c['dflt_value'] is not None else ""
            is_pk = c['pk'] > 0
            tables[tn].setdefault("columns", []).append({
                "column_id": c['cid'] + 1,
                "column_name": col_name,
                "data_type": base_type,
                "data_length": length,
                "data_precision": precision,
                "data_scale": scale,
                "nullable": 'N' if is_pk else nullable,  # PK 隐含 NOT NULL
                "data_default": default_val,
                "column_comment": "",
            })
            col_count += 1
            if is_pk:
                tables[tn].setdefault("primary_keys", []).append({
                    "column_name": col_name,
                    "constraint_name": "sqlite_autoindex",
                    "position": c['pk'],
                })
                pk_count += 1
    print(f"  {col_count} 个字段, {pk_count} 个主键字段")

    # 外键 (PRAGMA foreign_key_list)
    print("[3/5] 获取外键信息...")
    fk_count = 0
    for tn in tables:
        cursor.execute(f'PRAGMA foreign_key_list("{tn}")')
        for fk in cursor.fetchall():
            tables[tn].setdefault("foreign_keys", []).append({
                "column_name": fk['from'],
                "constraint_name": f"fk_{fk['id']}",
                "ref_table": fk['table'] or "",
                "ref_column": fk['to'] or "",
                "position": fk['seq'],
            })
            fk_count += 1
    print(f"  {fk_count} 个外键")

    # 索引 (PRAGMA index_list + index_info)
    print("[4/5] 获取索引信息...")
    idx_count = 0
    for tn in tables:
        cursor.execute(f'PRAGMA index_list("{tn}")')
        for idx in cursor.fetchall():
            idx_name = idx['name']
            is_unique = bool(idx['unique'])
            cursor.execute(f'PRAGMA index_info("{idx_name}")')
            idx_cols = [{"column_name": ic['name'], "position": ic['seqno'] + 1}
                        for ic in cursor.fetchall()]
            tables[tn].setdefault("indexes", {})
            tables[tn]["indexes"][idx_name] = {
                "uniqueness": "UNIQUE" if is_unique else "NONUNIQUE",
                "columns": idx_cols,
            }
            idx_count += 1
    print(f"  {idx_count} 个索引")

    cursor.close()
    conn.close()

    _build_unique_maps(tables)
    stats = _make_stats(tables, col_count, pk_count, fk_count, idx_count, config, 'sqlite')
    _save(tables, stats, output_file)


def _parse_sqlite_type(type_str):
    """解析 SQLite 类型字符串，返回 (base_type, length, precision, scale)"""
    type_str = type_str.strip().upper()
    m = re.match(r'^(\w+)\s*\((\d+)(?:\s*,\s*(\d+))?\)$', type_str)
    if m:
        base = m.group(1)
        p1 = int(m.group(2))
        p2 = int(m.group(3)) if m.group(3) else None
        if base in ('DECIMAL', 'NUMERIC') and p2 is not None:
            return base, None, p1, p2
        return base, p1, None, None
    return type_str, None, None, None


# ============================================================
# 公共函数
# ============================================================

def _build_unique_maps(tables):
    """为每张表构建唯一索引列映射（用于绿色标注）"""
    print("[5/5] 构建唯一索引列映射...")
    for tn in tables:
        indexes = tables[tn].get("indexes", {})
        unique_col_map = {}
        unique_indexes = {}
        for idx_name, idx_info in indexes.items():
            if idx_info["uniqueness"] == "UNIQUE":
                cols = [c["column_name"] for c in idx_info["columns"]]
                unique_indexes[idx_name] = cols
                for col in cols:
                    unique_col_map.setdefault(col, []).append(idx_name)
        tables[tn]["unique_column_map"] = unique_col_map
        tables[tn]["unique_indexes"] = unique_indexes


def _make_stats(tables, col_count, pk_count, fk_count, idx_count, config, db_type):
    host_str = ""
    if db_type == 'sqlite':
        host_str = config.get('database', '')
    else:
        host_str = f"{config.get('host', '')}:{config.get('port', '')}/{config.get('database') or config.get('service_name', '')}"
    return {
        "total_tables": len(tables),
        "total_columns": col_count,
        "total_primary_keys": pk_count,
        "total_foreign_keys": fk_count,
        "total_indexes": idx_count,
        "db_type": db_type,
        "schema_user": config.get('user', ''),
        "host": host_str,
    }


def _save(tables, stats, output_file):
    metadata = {"tables": tables, "stats": stats}
    with open(output_file, "w", encoding="utf-8") as f:
        json.dump(metadata, f, ensure_ascii=False, indent=2)
    file_size_mb = os.path.getsize(output_file) / 1024 / 1024
    print(f"\n{'='*60}")
    print(f"提取完成: {output_file} ({file_size_mb:.2f} MB)")
    print(f"统计: {stats['total_tables']}表, {stats['total_columns']}字段, {stats['total_indexes']}索引")
    print(f"数据库类型: {stats['db_type']}")
    print(f"{'='*60}")
    return metadata


# ============================================================
# 分发入口
# ============================================================

EXTRACTORS = {
    'oracle': extract_oracle,
    'mysql': extract_mysql,
    'postgresql': extract_postgresql,
    'sqlite': extract_sqlite,
}


def extract(config, output_file):
    db_type = config.get('db_type', 'oracle')
    extractor = EXTRACTORS.get(db_type)
    if not extractor:
        print(f"ERROR: 不支持的数据库类型 '{db_type}'", file=sys.stderr)
        sys.exit(1)
    print("=" * 60)
    print(f"数据库元数据提取 — {db_type.upper()}")
    print("=" * 60)
    extractor(config, output_file)


def main():
    parser = argparse.ArgumentParser(description="数据库元数据提取工具 (Oracle/MySQL/PostgreSQL/SQLite)")
    parser.add_argument("conn_string", nargs="?", help="连接字符串 (如 oracle://user/pass@host:port/service)")
    parser.add_argument("--db-type", choices=['oracle', 'mysql', 'postgresql', 'sqlite'], help="数据库类型 (自动检测时可省略)")
    parser.add_argument("-u", "--user", help="用户名")
    parser.add_argument("-p", "--password", help="密码")
    parser.add_argument("-H", "--host", help="主机地址")
    parser.add_argument("-P", "--port", type=int, help="端口")
    parser.add_argument("-D", "--database", help="数据库名 (MySQL/PG) 或文件路径 (SQLite)")
    parser.add_argument("-s", "--service", help="服务名 (Oracle)")
    parser.add_argument("--schema", default='public', help="Schema名 (PostgreSQL默认public)")
    parser.add_argument("-o", "--output", default="db_metadata.json", help="输出JSON文件路径")

    args = parser.parse_args()

    if args.conn_string:
        config = parse_conn_string(args.conn_string)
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
    elif args.database and args.db_type == 'sqlite':
        config = {'db_type': 'sqlite', 'database': args.database}
    else:
        parser.print_help()
        print("\n示例:")
        print("  python extract_metadata.py oracle://user/pass@host:1521/service -o meta.json")
        print("  python extract_metadata.py mysql://user/pass@host:3306/dbname -o meta.json")
        print("  python extract_metadata.py postgresql://user/pass@host:5432/dbname -o meta.json")
        print("  python extract_metadata.py sqlite:///path/to/file.db -o meta.json")
        print("  python extract_metadata.py --db-type mysql -u root -p pass -H localhost -P 3306 -D mydb -o meta.json")
        sys.exit(1)

    extract(config, args.output)


if __name__ == "__main__":
    main()
