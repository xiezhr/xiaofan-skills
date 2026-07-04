#!/usr/bin/env python3
"""
数据库表结构变更检测工具。

比较当前数据库元数据与基线，输出结构化差异报告。
支持 Oracle / MySQL / PostgreSQL / SQLite。

用法:
    # 连库提取 + 对比基线（首次无基线时全量输出为"新增"）
    python detect_changes.py --conn "oracle://user/pass@host:port/service" \
        --baseline baseline.json --output diff.json

    # 连库提取 + 对比 + 更新基线
    python detect_changes.py --conn "oracle://..." \
        --baseline baseline.json --output diff.json --update-baseline

    # 使用已提取的元数据JSON（不再连库）
    python detect_changes.py --metadata current.json \
        --baseline baseline.json --output diff.json --update-baseline

    # 读取配置文件
    python detect_changes.py --config sync_config.json --output diff.json --update-baseline

差异输出格式:
    {
        "sync_date": "2026-07-04T10:00:00",
        "has_changes": true,
        "summary": {
            "new_tables": 5,
            "deleted_tables": 0,
            "modified_tables": 12,
            "new_columns": 23,
            "deleted_columns": 2,
            "modified_columns": 8,
            "index_changes": 4,
            "comment_changes": 3
        },
        "changes": {
            "new_tables": { "TABLE_A": {...}, "TABLE_B": {...} },
            "deleted_tables": ["TABLE_X"],
            "modified_tables": {
                "TABLE_C": {
                    "new_columns": [...],
                    "deleted_columns": [...],
                    "modified_columns": [...],
                    "index_changes": {...},
                    "table_comment_changed": {"before": "...", "after": "..."}
                }
            }
        },
        "current_stats": {...},
        "baseline_stats": {...}
    }
"""

import json
import argparse
import os
import sys
import datetime

# 复用 extract_metadata.py 的提取逻辑
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)

from extract_metadata import parse_conn_string, extract as extract_metadata


# ============================================================
# 元数据加载
# ============================================================

def load_metadata(path):
    """从 JSON 文件加载元数据"""
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def extract_current_metadata(conn_str, output_path):
    """连接数据库提取当前元数据"""
    config = parse_conn_string(conn_str)
    print("=" * 60)
    print("步骤 1: 提取当前数据库元数据")
    print("=" * 60)
    extract_metadata(config, output_path)
    return load_metadata(output_path)


# ============================================================
# 变更对比
# ============================================================

# 需要比较的字段属性
COLUMN_PROPS = [
    "data_type",
    "data_length",
    "data_precision",
    "data_scale",
    "nullable",
    "data_default",
    "column_comment",
]


def compare_columns(baseline_cols, current_cols):
    """比较两组字段，返回差异

    Args:
        baseline_cols: 基线字段列表 [{column_name, data_type, ...}]
        current_cols: 当前字段列表

    Returns:
        {
            "new_columns": [...],
            "deleted_columns": [...],
            "modified_columns": [
                {
                    "column_name": "...",
                    "changes": {
                        "data_type": {"before": "VARCHAR2", "after": "NUMBER"},
                        ...
                    }
                }
            ]
        }
    """
    baseline_map = {c["column_name"]: c for c in baseline_cols}
    current_map = {c["column_name"]: c for c in current_cols}

    new_columns = []
    deleted_columns = []
    modified_columns = []

    # 新增字段
    for name, col in current_map.items():
        if name not in baseline_map:
            new_columns.append(col)

    # 删除字段
    for name, col in baseline_map.items():
        if name not in current_map:
            deleted_columns.append(col)

    # 修改字段
    for name, cur_col in current_map.items():
        if name not in baseline_map:
            continue
        base_col = baseline_map[name]
        changes = {}
        for prop in COLUMN_PROPS:
            base_val = base_col.get(prop)
            cur_val = cur_col.get(prop)
            # 规范化比较：None 和 "" 视为相同
            base_norm = base_val if base_val not in (None, "") else None
            cur_norm = cur_val if cur_val not in (None, "") else None
            if base_norm != cur_norm:
                changes[prop] = {"before": base_val, "after": cur_val}
        if changes:
            modified_columns.append({
                "column_name": name,
                "current": cur_col,
                "changes": changes,
            })

    return {
        "new_columns": new_columns,
        "deleted_columns": deleted_columns,
        "modified_columns": modified_columns,
    }


def compare_indexes(baseline_indexes, current_indexes):
    """比较索引差异

    Args:
        baseline_indexes: {index_name: {uniqueness, columns: [...]}}
        current_indexes: 同上

    Returns:
        {
            "new_indexes": {...},
            "deleted_indexes": [...],
            "modified_indexes": {...}
        }
    """
    new_indexes = {}
    deleted_indexes = []
    modified_indexes = {}

    for name, idx in current_indexes.items():
        if name not in baseline_indexes:
            new_indexes[name] = idx
        else:
            base_idx = baseline_indexes[name]
            # 比较 uniqueness
            if base_idx.get("uniqueness") != idx.get("uniqueness"):
                modified_indexes[name] = {
                    "before": base_idx,
                    "after": idx,
                    "change_type": "uniqueness",
                }
            # 比较列
            base_cols = [c["column_name"] for c in base_idx.get("columns", [])]
            cur_cols = [c["column_name"] for c in idx.get("columns", [])]
            if base_cols != cur_cols:
                modified_indexes[name] = {
                    "before": base_idx,
                    "after": idx,
                    "change_type": "columns",
                }

    for name, idx in baseline_indexes.items():
        if name not in current_indexes:
            deleted_indexes.append(name)

    return {
        "new_indexes": new_indexes,
        "deleted_indexes": deleted_indexes,
        "modified_indexes": modified_indexes,
    }


def compare_metadata(baseline_data, current_data):
    """比较两份完整元数据，返回差异报告

    Args:
        baseline_data: {tables: {...}, stats: {...}}
        current_data: {tables: {...}, stats: {...}}

    Returns:
        结构化差异报告
    """
    baseline_tables = baseline_data.get("tables", {})
    current_tables = current_data.get("tables", {})

    new_tables = {}
    deleted_tables = []
    modified_tables = {}

    # 新增表
    for tn, tinfo in current_tables.items():
        if tn not in baseline_tables:
            new_tables[tn] = tinfo

    # 删除表
    for tn, tinfo in baseline_tables.items():
        if tn not in current_tables:
            deleted_tables.append(tn)

    # 修改表
    for tn, cur_info in current_tables.items():
        if tn not in baseline_tables:
            continue
        base_info = baseline_tables[tn]

        table_changes = {}

        # 表注释变更
        base_comment = base_info.get("table_comment", "")
        cur_comment = cur_info.get("table_comment", "")
        if base_comment != cur_comment:
            table_changes["table_comment_changed"] = {
                "before": base_comment,
                "after": cur_comment,
            }

        # 字段变更
        base_cols = base_info.get("columns", [])
        cur_cols = cur_info.get("columns", [])
        col_diff = compare_columns(base_cols, cur_cols)
        if col_diff["new_columns"] or col_diff["deleted_columns"] or col_diff["modified_columns"]:
            table_changes["column_changes"] = col_diff

        # 索引变更
        base_indexes = base_info.get("indexes", {})
        cur_indexes = cur_info.get("indexes", {})
        idx_diff = compare_indexes(base_indexes, cur_indexes)
        if idx_diff["new_indexes"] or idx_diff["deleted_indexes"] or idx_diff["modified_indexes"]:
            table_changes["index_changes"] = idx_diff

        # 主键变更
        base_pks = base_info.get("primary_keys", [])
        cur_pks = cur_info.get("primary_keys", [])
        base_pk_cols = [pk["column_name"] for pk in base_pks]
        cur_pk_cols = [pk["column_name"] for pk in cur_pks]
        if base_pk_cols != cur_pk_cols:
            table_changes["primary_key_changed"] = {
                "before": base_pk_cols,
                "after": cur_pk_cols,
            }

        if table_changes:
            modified_tables[tn] = table_changes

    # 统计汇总
    new_col_count = sum(
        len(t.get("columns", []))
        for t in new_tables.values()
    )
    modified_col_count = sum(
        len(mc.get("column_changes", {}).get("new_columns", []))
        + len(mc.get("column_changes", {}).get("deleted_columns", []))
        + len(mc.get("column_changes", {}).get("modified_columns", []))
        for mc in modified_tables.values()
    )
    index_change_count = sum(
        len(mc.get("index_changes", {}).get("new_indexes", {}))
        + len(mc.get("index_changes", {}).get("deleted_indexes", []))
        + len(mc.get("index_changes", {}).get("modified_indexes", {}))
        for mc in modified_tables.values()
    )
    comment_change_count = sum(
        1 for mc in modified_tables.values()
        if "table_comment_changed" in mc
    )

    has_changes = bool(new_tables or deleted_tables or modified_tables)

    return {
        "sync_date": datetime.datetime.now().isoformat(timespec="seconds"),
        "has_changes": has_changes,
        "summary": {
            "new_tables": len(new_tables),
            "deleted_tables": len(deleted_tables),
            "modified_tables": len(modified_tables),
            "new_columns": new_col_count + sum(
                len(mc.get("column_changes", {}).get("new_columns", []))
                for mc in modified_tables.values()
            ),
            "deleted_columns": sum(
                len(mc.get("column_changes", {}).get("deleted_columns", []))
                for mc in modified_tables.values()
            ),
            "modified_columns": sum(
                len(mc.get("column_changes", {}).get("modified_columns", []))
                for mc in modified_tables.values()
            ),
            "index_changes": index_change_count,
            "comment_changes": comment_change_count,
        },
        "changes": {
            "new_tables": new_tables,
            "deleted_tables": deleted_tables,
            "modified_tables": modified_tables,
        },
        "current_stats": current_data.get("stats", {}),
        "baseline_stats": baseline_data.get("stats", {}),
    }


# ============================================================
# 主流程
# ============================================================

def run_detection(conn_str=None, metadata_path=None, baseline_path=None,
                  output_path=None, update_baseline=False,
                  current_meta_cache=None):
    """执行变更检测的主函数

    Args:
        conn_str: 数据库连接字符串（连库模式）
        metadata_path: 已有元数据JSON路径（离线模式）
        baseline_path: 基线JSON路径
        output_path: 差异报告输出路径
        update_baseline: 是否更新基线
        current_meta_cache: 当前元数据缓存路径（连库时临时存放）

    Returns:
        差异报告 dict
    """
    # 1. 获取当前元数据
    if metadata_path:
        print("=" * 60)
        print("步骤 1: 加载已有元数据")
        print("=" * 60)
        current_data = load_metadata(metadata_path)
        print(f"  已加载: {metadata_path}")
        print(f"  表数: {current_data.get('stats', {}).get('total_tables', '?')}")
    elif conn_str:
        cache_path = current_meta_cache or os.path.join(
            os.path.dirname(output_path or "."), "_current_metadata.json"
        )
        current_data = extract_current_metadata(conn_str, cache_path)
    else:
        print("ERROR: 需要提供 --conn 或 --metadata 参数", file=sys.stderr)
        sys.exit(1)

    # 2. 加载基线
    baseline_data = None
    if baseline_path and os.path.exists(baseline_path):
        print(f"\n步骤 2: 加载基线元数据")
        print(f"  基线文件: {baseline_path}")
        baseline_data = load_metadata(baseline_path)
        print(f"  基线表数: {baseline_data.get('stats', {}).get('total_tables', '?')}")
    else:
        print(f"\n步骤 2: 无基线文件，视为首次运行")
        print(f"  所有表将被标记为'新增'")

    # 3. 对比
    print(f"\n步骤 3: 对比元数据差异...")
    if baseline_data:
        diff = compare_metadata(baseline_data, current_data)
    else:
        # 首次运行，全部视为新增
        diff = {
            "sync_date": datetime.datetime.now().isoformat(timespec="seconds"),
            "has_changes": True,
            "is_initial_sync": True,
            "summary": {
                "new_tables": len(current_data.get("tables", {})),
                "deleted_tables": 0,
                "modified_tables": 0,
                "new_columns": current_data.get("stats", {}).get("total_columns", 0),
                "deleted_columns": 0,
                "modified_columns": 0,
                "index_changes": 0,
                "comment_changes": 0,
            },
            "changes": {
                "new_tables": current_data.get("tables", {}),
                "deleted_tables": [],
                "modified_tables": {},
            },
            "current_stats": current_data.get("stats", {}),
            "baseline_stats": {},
        }

    # 打印摘要
    s = diff["summary"]
    print(f"\n{'='*60}")
    print(f"变更检测完成")
    print(f"{'='*60}")
    print(f"  新增表:   {s['new_tables']}")
    print(f"  删除表:   {s['deleted_tables']}")
    print(f"  修改表:   {s['modified_tables']}")
    print(f"  新增字段: {s['new_columns']}")
    print(f"  删除字段: {s['deleted_columns']}")
    print(f"  修改字段: {s['modified_columns']}")
    print(f"  索引变更: {s['index_changes']}")
    print(f"  注释变更: {s['comment_changes']}")
    print(f"  有变更:   {'是' if diff['has_changes'] else '否'}")

    # 4. 输出差异报告
    if output_path:
        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(diff, f, ensure_ascii=False, indent=2)
        print(f"\n差异报告已保存: {output_path}")

    # 5. 更新基线
    if update_baseline and baseline_path:
        with open(baseline_path, "w", encoding="utf-8") as f:
            json.dump(current_data, f, ensure_ascii=False, indent=2)
        print(f"基线已更新: {baseline_path}")
    elif update_baseline and not baseline_data and baseline_path:
        # 首次运行，创建基线
        with open(baseline_path, "w", encoding="utf-8") as f:
            json.dump(current_data, f, ensure_ascii=False, indent=2)
        print(f"基线已创建: {baseline_path}")

    # 6. 保留当前元数据缓存（供 sync_to_feishu.py 更新基线用）
    # 不清理 current_meta_cache，sync 脚本成功后会将其复制为新的基线

    return diff


def load_config(config_path):
    """加载配置文件"""
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def main():
    parser = argparse.ArgumentParser(
        description="数据库表结构变更检测工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    # 数据源（三选一）
    parser.add_argument("--conn", help="数据库连接字符串")
    parser.add_argument("--metadata", help="已有元数据JSON路径（离线模式）")
    parser.add_argument("--config", help="配置文件路径（从中读取连接信息等）")

    # 输出
    parser.add_argument("--baseline", help="基线元数据JSON路径")
    parser.add_argument("--output", "-o", default="diff_report.json",
                        help="差异报告输出路径 (默认 diff_report.json)")
    parser.add_argument("--update-baseline", action="store_true",
                        help="检测后更新基线文件")

    args = parser.parse_args()

    # 从配置文件读取
    conn_str = args.conn
    metadata_path = args.metadata
    baseline_path = args.baseline
    output_path = args.output
    current_meta_cache = None

    if args.config:
        config = load_config(args.config)
        db_config = config.get("database", {})
        if not conn_str:
            conn_str = db_config.get("connection", "")
        paths = config.get("paths", {})
        if not baseline_path:
            baseline_path = paths.get("baseline", "baseline_metadata.json")
        if not metadata_path:
            metadata_path = paths.get("metadata", "") or paths.get("current_metadata", "")
            if not os.path.exists(metadata_path):
                metadata_path = None
        if output_path == "diff_report.json":
            output_path = paths.get("diff_output", "diff_report.json")
        # 连库模式下，当前元数据缓存路径（保留供 sync 脚本使用）
        if conn_str and not metadata_path:
            current_meta_cache = paths.get("current_metadata", "")

    if not conn_str and not metadata_path:
        parser.print_help()
        print("\nERROR: 需要提供 --conn、--metadata 或 --config 参数", file=sys.stderr)
        sys.exit(1)

    if not baseline_path:
        print("ERROR: 需要提供 --baseline 或 --config 参数指定基线路径", file=sys.stderr)
        sys.exit(1)

    run_detection(
        conn_str=conn_str,
        metadata_path=metadata_path,
        baseline_path=baseline_path,
        output_path=output_path,
        update_baseline=args.update_baseline,
        current_meta_cache=current_meta_cache,
    )


if __name__ == "__main__":
    main()
