#!/usr/bin/env python3
"""
飞书多维表格同步脚本。

将数据库表结构元数据同步到飞书多维表格（Base）。
支持初始全量同步和基于差异报告的增量同步。

用法:
    # 初始全量同步
    python sync_to_feishu.py --config sync_config.json --metadata baseline_metadata.json --initial

    # 增量同步（基于 diff 报告）
    python sync_to_feishu.py --config sync_config.json --diff last_diff.json --incremental

    # 增量同步并更新基线
    python sync_to_feishu.py --config sync_config.json --diff last_diff.json --incremental --update-baseline
"""

import json
import subprocess
import argparse
import os
import sys
import time
import datetime
import re

# ============================================================
# 工具函数
# ============================================================

def clean_text(val):
    """清理文本值：过滤非法控制字符，None 转空字符串"""
    if val is None:
        return ""
    s = str(val)
    # 过滤非法控制字符（保留换行、制表符）
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', s)
    return s.strip()


def find_lark_cli():
    """查找 lark-cli 可执行文件路径（兼容 Windows/Unix）"""
    import shutil
    # 1. PATH 中查找
    cli = shutil.which("lark-cli")
    if cli:
        return cli
    # 2. Windows 下查 .cmd
    if sys.platform == "win32":
        cli = shutil.which("lark-cli.cmd")
        if cli:
            return cli
        # 3. 已知安装路径
        known = os.path.expanduser(
            "~/.workbuddy/binaries/node/cli-connector-packages/lark-cli.cmd"
        )
        if os.path.exists(known):
            return known
    return "lark-cli"  # 回退，让系统报错


LARK_CLI = None  # 延迟初始化


def call_lark_cli(args, max_retries=3, retry_delay=5):
    """调用 lark-cli 命令，支持重试

    Returns:
        成功时返回解析后的 JSON dict，失败返回 None
    """
    global LARK_CLI
    if LARK_CLI is None:
        LARK_CLI = find_lark_cli()

    # 构建命令字符串（shell=True 模式，兼容 Windows .cmd 和 @file 语法）
    parts = [f'"{LARK_CLI}"']
    for arg in args:
        if arg.startswith("@"):
            parts.append(arg)  # @filepath 不加引号
        elif " " in arg or '"' in arg:
            parts.append(f'"{arg}"')
        else:
            parts.append(arg)
    cmd_str = " ".join(parts)

    for attempt in range(max_retries):
        try:
            result = subprocess.run(
                cmd_str,
                capture_output=True, text=True, encoding="utf-8",
                timeout=120,
                shell=True,
            )
        except subprocess.TimeoutExpired:
            print(f"    超时，重试 ({attempt+1}/{max_retries})")
            time.sleep(retry_delay)
            continue
        except FileNotFoundError:
            print(f"    错误: 找不到 lark-cli ({LARK_CLI})")
            return None

        if result.returncode == 0:
            try:
                return json.loads(result.stdout) if result.stdout.strip() else {"ok": True}
            except json.JSONDecodeError:
                return {"ok": True, "raw": result.stdout}

        # 速率限制
        combined = (result.stdout or "") + (result.stderr or "")
        if "1254291" in combined:
            wait = retry_delay * (attempt + 1)
            print(f"    速率限制，等待 {wait}s 后重试 ({attempt+1}/{max_retries})")
            time.sleep(wait)
            continue

        # 其他错误
        print(f"    错误: {combined[:200]}")
        if attempt < max_retries - 1:
            time.sleep(retry_delay)
            continue
        return None

    return None


def batch_create_records(base_token, table_id, fields, rows, batch_size=200):
    """批量创建记录到飞书多维表格

    Args:
        base_token: 飞书 Base token
        table_id: 目标表 ID
        fields: 字段名列表
        rows: 二维数据行
        batch_size: 每批最大行数（飞书限制 200）

    Returns:
        (success: bool, created_count: int)
    """
    total = len(rows)
    if total == 0:
        return True, 0

    success_count = 0
    total_batches = (total + batch_size - 1) // batch_size

    for i in range(0, total, batch_size):
        batch = rows[i:i + batch_size]
        batch_num = i // batch_size + 1

        payload = {"fields": fields, "rows": batch}

        # 写入临时文件（使用 CWD 相对路径，兼容 Windows）
        temp_file = "_batch_tmp.json"
        with open(temp_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)

        print(f"  批次 {batch_num}/{total_batches} ({len(batch)} 条)...", end=" ", flush=True)

        result = call_lark_cli([
            "base", "+record-batch-create",
            "--base-token", base_token,
            "--table-id", table_id,
            "--json", f"@{temp_file}",
            "--as", "user",
        ])

        try:
            os.remove(temp_file)
        except OSError:
            pass

        if result and result.get("ok"):
            success_count += len(batch)
            print("OK")
        else:
            print("FAILED")
            return False, success_count

        # 批次间短暂延迟，避免速率限制
        time.sleep(0.3)

    return True, success_count


# ============================================================
# 数据准备
# ============================================================

OVERVIEW_FIELDS = ["表名", "表描述", "字段数", "索引数", "主键字段", "状态", "最后同步时间"]
COLUMN_FIELDS = ["表名", "序号", "字段名", "数据类型", "长度", "可空", "默认值", "注释", "是否主键", "唯一索引", "状态"]
CHANGELOG_FIELDS = ["同步日期", "表名", "变更类型", "字段名", "变更前", "变更后", "变更详情"]


def prepare_overview_rows(tables_dict, status="未变", sync_time=None):
    """准备表结构总览的数据行"""
    if sync_time is None:
        sync_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows = []
    for table_name, table_info in tables_dict.items():
        columns = table_info.get("columns", [])
        indexes = table_info.get("indexes", {})
        pks = table_info.get("primary_keys", [])
        pk_cols = ", ".join([pk["column_name"] for pk in pks]) if pks else ""

        rows.append([
            clean_text(table_name),
            clean_text(table_info.get("table_comment", "")),
            len(columns),
            len(indexes),
            clean_text(pk_cols),
            status,
            sync_time,
        ])
    return rows


def prepare_column_rows(tables_dict, status="未变"):
    """准备字段明细的数据行"""
    rows = []
    for table_name, table_info in tables_dict.items():
        columns = table_info.get("columns", [])
        pks = table_info.get("primary_keys", [])
        pk_cols = set(pk["column_name"] for pk in pks)
        unique_map = table_info.get("unique_column_map", {})

        for col in columns:
            col_name = clean_text(col.get("column_name", ""))

            # 数据类型
            data_type = clean_text(col.get("data_type", ""))

            # 长度/精度
            length = col.get("data_length")
            precision = col.get("data_precision")
            scale = col.get("data_scale")
            length_str = ""
            if precision is not None and scale is not None:
                length_str = f"{precision},{scale}"
            elif precision is not None:
                length_str = str(precision)
            elif length is not None:
                length_str = str(length)

            # 可空
            nullable = col.get("nullable", "Y")
            if nullable not in ("Y", "N"):
                nullable = "Y"

            # 默认值
            default_val = clean_text(col.get("data_default", ""))

            # 注释
            comment = clean_text(col.get("column_comment", ""))

            # 主键
            is_pk = "是" if col_name in pk_cols else "否"

            # 唯一索引
            unique_idx = ""
            if col_name in unique_map:
                idx_names = unique_map[col_name]
                if isinstance(idx_names, list):
                    unique_idx = ", ".join(idx_names)
                else:
                    unique_idx = str(idx_names)

            rows.append([
                clean_text(table_name),
                col.get("column_id", 0) or 0,
                col_name,
                data_type,
                length_str,
                nullable,
                default_val,
                comment,
                is_pk,
                unique_idx,
                status,
            ])
    return rows


def prepare_changelog_rows(diff, sync_time=None):
    """从差异报告准备变更日志数据行"""
    if sync_time is None:
        sync_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows = []
    changes = diff.get("changes", {})

    # 新增表
    for table_name in changes.get("new_tables", {}):
        table_info = changes["new_tables"][table_name]
        col_count = len(table_info.get("columns", []))
        rows.append([sync_time, clean_text(table_name), "新增表", "", "", "", f"新增表，{col_count}个字段"])

    # 删除表
    for table_name in changes.get("deleted_tables", []):
        rows.append([sync_time, clean_text(table_name), "删除表", "", "", "", "表已删除"])

    # 修改表
    for table_name, table_changes in changes.get("modified_tables", {}).items():
        tn = clean_text(table_name)

        # 字段变更
        col_changes = table_changes.get("column_changes", {})
        for col in col_changes.get("new_columns", []):
            rows.append([sync_time, tn, "新增字段", clean_text(col.get("column_name", "")), "", "", clean_text(col)])
        for col in col_changes.get("deleted_columns", []):
            rows.append([sync_time, tn, "删除字段", clean_text(col.get("column_name", "")), clean_text(col), "", "删除字段"])
        for col in col_changes.get("modified_columns", []):
            changes_detail = json.dumps(col.get("changes", {}), ensure_ascii=False)
            rows.append([sync_time, tn, "修改字段", clean_text(col.get("column_name", "")), "", "", clean_text(changes_detail)])

        # 索引变更
        idx_changes = table_changes.get("index_changes", {})
        if idx_changes.get("new_indexes") or idx_changes.get("deleted_indexes") or idx_changes.get("modified_indexes"):
            detail = json.dumps(idx_changes, ensure_ascii=False)
            rows.append([sync_time, tn, "索引变更", "", "", "", clean_text(detail)])

        # 表注释变更
        if "table_comment_changed" in table_changes:
            tc = table_changes["table_comment_changed"]
            rows.append([sync_time, tn, "注释变更", "", clean_text(tc.get("before", "")), clean_text(tc.get("after", "")), "表注释变更"])

        # 主键变更
        if "primary_key_changed" in table_changes:
            pk = table_changes["primary_key_changed"]
            before = ", ".join(pk.get("before", []))
            after = ", ".join(pk.get("after", []))
            rows.append([sync_time, tn, "主键变更", "", before, after, "主键变更"])

    return rows


# ============================================================
# 同步逻辑
# ============================================================

def initial_sync(config, metadata_path):
    """初始全量同步"""
    with open(metadata_path, "r", encoding="utf-8") as f:
        metadata = json.load(f)

    feishu = config["feishu"]
    base_token = feishu["base_token"]
    table_ids = feishu["table_ids"]
    sync_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    tables = metadata.get("tables", {})
    total_tables = len(tables)
    total_cols = sum(len(t.get("columns", [])) for t in tables.values())

    print("=" * 60)
    print("初始全量同步到飞书多维表格")
    print(f"  Base: {feishu.get('base_url', base_token)}")
    print(f"  表数: {total_tables}, 字段数: {total_cols}")
    print(f"  同步时间: {sync_time}")
    print("=" * 60)

    # 1. 表结构总览
    print(f"\n[1/2] 同步表结构总览 ({total_tables} 条)...")
    overview_rows = prepare_overview_rows(tables, status="未变", sync_time=sync_time)
    ok, count = batch_create_records(base_token, table_ids["overview"], OVERVIEW_FIELDS, overview_rows)
    if not ok:
        print(f"  表结构总览同步失败: 已同步 {count} 条")
        return False
    print(f"  完成: {count} 条记录")

    # 2. 字段明细
    print(f"\n[2/2] 同步字段明细 ({total_cols} 条)...")
    column_rows = prepare_column_rows(tables, status="未变")
    ok, count = batch_create_records(base_token, table_ids["columns"], COLUMN_FIELDS, column_rows)
    if not ok:
        print(f"  字段明细同步失败: 已同步 {count} 条")
        return False
    print(f"  完成: {count} 条记录")

    print("\n" + "=" * 60)
    print("初始全量同步完成!")
    print(f"  飞书文档: {feishu.get('base_url', '')}")
    print("=" * 60)
    return True


def incremental_sync(config, diff_path, update_baseline=False):
    """增量同步"""
    with open(diff_path, "r", encoding="utf-8") as f:
        diff = json.load(f)

    if not diff.get("has_changes"):
        print("无变更，跳过同步")
        return True

    feishu = config["feishu"]
    base_token = feishu["base_token"]
    table_ids = feishu["table_ids"]
    sync_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    changes = diff.get("changes", {})
    new_tables = changes.get("new_tables", {})
    deleted_tables = changes.get("deleted_tables", [])
    modified_tables = changes.get("modified_tables", {})

    s = diff.get("summary", {})
    print("=" * 60)
    print("增量同步到飞书多维表格")
    print(f"  新增表: {s.get('new_tables', 0)}, 删除表: {s.get('deleted_tables', 0)}, 修改表: {s.get('modified_tables', 0)}")
    print(f"  同步时间: {sync_time}")
    print("=" * 60)

    # 1. 新增表 → 添加到表结构总览 + 字段明细
    if new_tables:
        print(f"\n[1] 新增表 ({len(new_tables)} 张)...")

        # 表结构总览
        overview_rows = prepare_overview_rows(new_tables, status="新增", sync_time=sync_time)
        ok, count = batch_create_records(base_token, table_ids["overview"], OVERVIEW_FIELDS, overview_rows)
        print(f"  表结构总览: +{count} 条")

        # 字段明细
        column_rows = prepare_column_rows(new_tables, status="新增")
        if column_rows:
            ok, count = batch_create_records(base_token, table_ids["columns"], COLUMN_FIELDS, column_rows)
            print(f"  字段明细: +{count} 条")

    # 2. 修改表 → 添加变更字段到字段明细 + 变更日志
    if modified_tables:
        print(f"\n[2] 修改表 ({len(modified_tables)} 张)...")

        # 收集新增/修改的字段
        new_column_rows = []
        for table_name, table_changes in modified_tables.items():
            col_changes = table_changes.get("column_changes", {})
            new_cols = col_changes.get("new_columns", [])
            if new_cols:
                # 为新字段准备行
                table_info = {"columns": new_cols}
                single_table = {table_name: table_info}
                new_column_rows.extend(prepare_column_rows(single_table, status="新增"))

        if new_column_rows:
            ok, count = batch_create_records(base_token, table_ids["columns"], COLUMN_FIELDS, new_column_rows)
            print(f"  字段明细(新增字段): +{count} 条")

    # 3. 变更日志
    changelog_rows = prepare_changelog_rows(diff, sync_time)
    if changelog_rows:
        print(f"\n[3] 变更日志 ({len(changelog_rows)} 条)...")
        ok, count = batch_create_records(base_token, table_ids["changelog"], CHANGELOG_FIELDS, changelog_rows)
        print(f"  变更日志: +{count} 条")

    # 4. 更新基线
    if update_baseline:
        baseline_path = config.get("paths", {}).get("baseline", "")
        current_meta_path = config.get("paths", {}).get("current_metadata", "")
        if current_meta_path and os.path.exists(current_meta_path) and baseline_path:
            import shutil
            shutil.copy2(current_meta_path, baseline_path)
            print(f"\n[4] 基线已更新: {baseline_path}")

    print("\n" + "=" * 60)
    print("增量同步完成!")
    print("=" * 60)
    return True


# ============================================================
# 主入口
# ============================================================

def main():
    parser = argparse.ArgumentParser(description="飞书多维表格同步脚本")
    parser.add_argument("--config", required=True, help="配置文件路径 (sync_config.json)")
    parser.add_argument("--metadata", help="元数据JSON路径（初始同步用）")
    parser.add_argument("--diff", help="差异报告JSON路径（增量同步用）")
    parser.add_argument("--initial", action="store_true", help="初始全量同步")
    parser.add_argument("--incremental", action="store_true", help="增量同步")
    parser.add_argument("--update-baseline", action="store_true", help="同步后更新基线")

    args = parser.parse_args()

    with open(args.config, "r", encoding="utf-8") as f:
        config = json.load(f)

    if args.initial:
        if not args.metadata:
            print("ERROR: --initial 模式需要 --metadata 参数", file=sys.stderr)
            sys.exit(1)
        success = initial_sync(config, args.metadata)
    elif args.incremental:
        if not args.diff:
            print("ERROR: --incremental 模式需要 --diff 参数", file=sys.stderr)
            sys.exit(1)
        success = incremental_sync(config, args.diff, args.update_baseline)
    else:
        print("ERROR: 需要 --initial 或 --incremental 参数", file=sys.stderr)
        sys.exit(1)

    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
