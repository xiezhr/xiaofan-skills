#!/usr/bin/env python3
"""
飞书文档同步脚本 - 将数据库表结构以 Excel 风格写入飞书在线文档。

支持两种模式:
    1. 初始全量同步 (--initial): 创建新文档，写入全部表结构和字段明细
    2. 重建同步 (--rebuild): 覆盖已有文档，用最新元数据重建全部内容

文档结构:
    - 标题 + 数据库元信息 (callout)
    - 表结构总览 (大表格，分批写入)
    - 字段明细 (每张表一个标题 + 字段表格)
    - 变更日志 (初始为空，rebuild 时可附带 diff)

用法:
    # 初始全量同步
    python sync_doc_to_feishu.py --config sync_config.json --metadata baseline_metadata.json --initial

    # 重建已有文档（增量同步用）
    python sync_doc_to_feishu.py --config sync_config.json --metadata current_metadata.json --rebuild

    # 重建并附带变更日志
    python sync_doc_to_feishu.py --config sync_config.json --metadata current_metadata.json --rebuild --diff last_diff.json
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
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', s)
    return s.strip()


def escape_xml(text):
    """转义 XML 文本内容（标签内部的文本）"""
    if text is None:
        return ""
    s = str(text)
    s = s.replace("&", "&amp;")
    s = s.replace("<", "&lt;")
    s = s.replace(">", "&gt;")
    return s


def find_lark_cli():
    """查找 lark-cli 可执行文件路径（兼容 Windows/Unix）"""
    import shutil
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


LARK_CLI = None


def call_lark_cli(args, stdin_content=None, max_retries=3, retry_delay=5, timeout=180):
    """调用 lark-cli 命令，支持 stdin 输入和重试

    Args:
        args: 命令参数列表（不含 lark-cli 本身）
        stdin_content: 若提供，通过 stdin 传入内容（用于 --content -）
        max_retries: 最大重试次数
        retry_delay: 重试间隔秒数
        timeout: 超时秒数

    Returns:
        成功时返回解析后的 JSON dict，失败返回 None
    """
    global LARK_CLI
    if LARK_CLI is None:
        LARK_CLI = find_lark_cli()

    # 构建命令字符串（shell=True 模式，兼容 Windows .cmd）
    parts = [f'"{LARK_CLI}"']
    for arg in args:
        if arg.startswith("@"):
            parts.append(arg)
        elif " " in arg or '"' in arg:
            parts.append(f'"{arg}"')
        else:
            parts.append(arg)
    cmd_str = " ".join(parts)

    for attempt in range(max_retries):
        try:
            result = subprocess.run(
                cmd_str,
                input=stdin_content,
                capture_output=True, text=True, encoding="utf-8",
                timeout=timeout,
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
        if "1254291" in combined or "rate" in combined.lower():
            wait = retry_delay * (attempt + 1)
            print(f"    速率限制，等待 {wait}s 后重试 ({attempt+1}/{max_retries})")
            time.sleep(wait)
            continue

        # 其他错误
        err_msg = combined[:300] if combined else "(no output)"
        print(f"    错误 (exit={result.returncode}): {err_msg}")
        if attempt < max_retries - 1:
            time.sleep(retry_delay)
            continue
        return None

    return None


# ============================================================
# XML 生成
# ============================================================

def generate_overview_table_xml(tables_list, start_seq=1):
    """生成表结构总览表格 XML

    Args:
        tables_list: [(table_name, table_info), ...] 列表
        start_seq: 起始序号

    Returns:
        XML 字符串
    """
    # 表头
    header = (
        '<tr>'
        '<th background-color="light-gray">序号</th>'
        '<th background-color="light-gray">表名</th>'
        '<th background-color="light-gray">表注释</th>'
        '<th background-color="light-gray">字段数</th>'
        '<th background-color="light-gray">主键</th>'
        '</tr>'
    )

    rows = []
    for i, (table_name, table_info) in enumerate(tables_list):
        seq = start_seq + i
        cols = table_info.get("columns", [])
        pks = table_info.get("primary_keys", [])
        pk_str = ", ".join([pk.get("column_name", "") for pk in pks]) if pks else "-"

        # 主键列用特殊颜色
        pk_display = escape_xml(clean_text(pk_str)) if pk_str != "-" else '<span text-color="gray">-</span>'

        rows.append(
            f'<tr>'
            f'<td>{seq}</td>'
            f'<td>{escape_xml(clean_text(table_name))}</td>'
            f'<td>{escape_xml(clean_text(table_info.get("table_comment", "")))}</td>'
            f'<td>{len(cols)}</td>'
            f'<td>{pk_display}</td>'
            f'</tr>'
        )

    return (
        '<table>'
        '<thead>' + header + '</thead>'
        '<tbody>' + ''.join(rows) + '</tbody>'
        '</table>'
    )


def generate_field_detail_xml(table_name, table_info):
    """生成单个表的字段明细 XML（标题 + 表格）

    Args:
        table_name: 表名
        table_info: 表元信息

    Returns:
        XML 字符串
    """
    cols = table_info.get("columns", [])
    pks = table_info.get("primary_keys", [])
    pk_cols = set(pk.get("column_name", "") for pk in pks)

    comment = clean_text(table_info.get("table_comment", ""))
    heading_text = escape_xml(table_name)
    if comment:
        heading_text += f'（{escape_xml(comment)}）'

    # 表头
    header = (
        '<tr>'
        '<th background-color="light-gray">序号</th>'
        '<th background-color="light-gray">字段名</th>'
        '<th background-color="light-gray">数据类型</th>'
        '<th background-color="light-gray">长度</th>'
        '<th background-color="light-gray">可空</th>'
        '<th background-color="light-gray">默认值</th>'
        '<th background-color="light-gray">主键</th>'
        '<th background-color="light-gray">注释</th>'
        '</tr>'
    )

    rows = []
    for col in cols:
        col_name = escape_xml(clean_text(col.get("column_name", "")))
        data_type = escape_xml(clean_text(col.get("data_type", "")))

        # 长度/精度
        length = col.get("data_length")
        precision = col.get("data_precision")
        scale = col.get("data_scale")
        if precision is not None and scale is not None and scale != 0:
            length_str = f"{precision},{scale}"
        elif precision is not None:
            length_str = str(precision)
        elif length is not None:
            length_str = str(length)
        else:
            length_str = "-"

        nullable = col.get("nullable", "Y")
        nullable_str = "是" if nullable == "Y" else '<b>否</b>'

        default_val = escape_xml(clean_text(col.get("data_default", "")))
        if not default_val:
            default_val = '<span text-color="gray">-</span>'

        col_comment = escape_xml(clean_text(col.get("column_comment", "")))
        if not col_comment:
            col_comment = '<span text-color="gray">-</span>'

        is_pk = "PK" if col.get("column_name", "") in pk_cols else ""
        pk_display = f'<b><span text-color="blue">PK</span></b>' if is_pk else ""

        seq = col.get("column_id", 0) or 0

        rows.append(
            f'<tr>'
            f'<td>{seq}</td>'
            f'<td>{col_name}</td>'
            f'<td>{data_type}</td>'
            f'<td>{length_str}</td>'
            f'<td>{nullable_str}</td>'
            f'<td>{default_val}</td>'
            f'<td>{pk_display}</td>'
            f'<td>{col_comment}</td>'
            f'</tr>'
        )

    return (
        f'<h3>{heading_text}</h3>'
        '<table>'
        '<thead>' + header + '</thead>'
        '<tbody>' + ''.join(rows) + '</tbody>'
        '</table>'
    )


def generate_changelog_xml(diff, sync_time):
    """从 diff 报告生成变更日志 XML

    Args:
        diff: 差异报告 dict
        sync_time: 同步时间字符串

    Returns:
        XML 字符串
    """
    if not diff or not diff.get("has_changes"):
        return (
            '<h1>变更日志</h1>'
            '<callout emoji="✅" background-color="light-green" border-color="green">'
            f'<p>本次同步（{sync_time}）未检测到表结构变更。</p>'
            '</callout>'
        )

    changes = diff.get("changes", {})
    summary = diff.get("summary", {})

    # 摘要
    summary_xml = (
        f'<p>本次同步（{sync_time}）检测到变更：'
        f'新增表 {summary.get("new_tables", 0)} 张，'
        f'删除表 {summary.get("deleted_tables", 0)} 张，'
        f'修改表 {summary.get("modified_tables", 0)} 张'
        f'</p>'
    )

    rows = []
    # 表头
    rows.append(
        '<tr>'
        '<th background-color="light-gray">表名</th>'
        '<th background-color="light-gray">变更类型</th>'
        '<th background-color="light-gray">字段名</th>'
        '<th background-color="light-gray">变更详情</th>'
        '</tr>'
    )

    # 新增表
    for table_name in changes.get("new_tables", {}):
        table_info = changes["new_tables"][table_name]
        col_count = len(table_info.get("columns", []))
        rows.append(
            f'<tr>'
            f'<td>{escape_xml(clean_text(table_name))}</td>'
            f'<td><span text-color="green">新增表</span></td>'
            f'<td>-</td>'
            f'<td>新增表，{col_count} 个字段</td>'
            f'</tr>'
        )

    # 删除表
    for table_name in changes.get("deleted_tables", []):
        rows.append(
            f'<tr>'
            f'<td>{escape_xml(clean_text(table_name))}</td>'
            f'<td><span text-color="red">删除表</span></td>'
            f'<td>-</td>'
            f'<td>表已删除</td>'
            f'</tr>'
        )

    # 修改表
    for table_name, table_changes in changes.get("modified_tables", {}).items():
        tn = escape_xml(clean_text(table_name))

        # 字段变更
        col_changes = table_changes.get("column_changes", {})
        for col in col_changes.get("new_columns", []):
            rows.append(
                f'<tr>'
                f'<td>{tn}</td>'
                f'<td><span text-color="green">新增字段</span></td>'
                f'<td>{escape_xml(clean_text(col.get("column_name", "")))}</td>'
                f'<td>{escape_xml(clean_text(col.get("data_type", "")))}</td>'
                f'</tr>'
            )
        for col in col_changes.get("deleted_columns", []):
            rows.append(
                f'<tr>'
                f'<td>{tn}</td>'
                f'<td><span text-color="red">删除字段</span></td>'
                f'<td>{escape_xml(clean_text(col.get("column_name", "")))}</td>'
                f'<td>-</td>'
                f'</tr>'
            )
        for col in col_changes.get("modified_columns", []):
            change_detail = json.dumps(col.get("changes", {}), ensure_ascii=False)
            rows.append(
                f'<tr>'
                f'<td>{tn}</td>'
                f'<td><span text-color="orange">修改字段</span></td>'
                f'<td>{escape_xml(clean_text(col.get("column_name", "")))}</td>'
                f'<td>{escape_xml(clean_text(change_detail))}</td>'
                f'</tr>'
            )

        # 索引变更
        idx_changes = table_changes.get("index_changes", {})
        if idx_changes.get("new_indexes") or idx_changes.get("deleted_indexes") or idx_changes.get("modified_indexes"):
            detail_parts = []
            if idx_changes.get("new_indexes"):
                detail_parts.append(f"新增索引: {len(idx_changes['new_indexes'])}")
            if idx_changes.get("deleted_indexes"):
                detail_parts.append(f"删除索引: {len(idx_changes['deleted_indexes'])}")
            if idx_changes.get("modified_indexes"):
                detail_parts.append(f"修改索引: {len(idx_changes['modified_indexes'])}")
            rows.append(
                f'<tr>'
                f'<td>{tn}</td>'
                f'<td><span text-color="blue">索引变更</span></td>'
                f'<td>-</td>'
                f'<td>{escape_xml("; ".join(detail_parts))}</td>'
                f'</tr>'
            )

        # 表注释变更
        if "table_comment_changed" in table_changes:
            tc = table_changes["table_comment_changed"]
            rows.append(
                f'<tr>'
                f'<td>{tn}</td>'
                f'<td><span text-color="yellow">注释变更</span></td>'
                f'<td>-</td>'
                f'<td>{escape_xml(clean_text(tc.get("before", "")))} -> {escape_xml(clean_text(tc.get("after", "")))}</td>'
                f'</tr>'
            )

        # 主键变更
        if "primary_key_changed" in table_changes:
            pk = table_changes["primary_key_changed"]
            before = ", ".join(pk.get("before", []))
            after = ", ".join(pk.get("after", []))
            rows.append(
                f'<tr>'
                f'<td>{tn}</td>'
                f'<td><span text-color="purple">主键变更</span></td>'
                f'<td>-</td>'
                f'<td>{escape_xml(before)} -> {escape_xml(after)}</td>'
                f'</tr>'
            )

    return (
        '<h1>变更日志</h1>'
        + summary_xml +
        '<table>'
        '<thead>' + rows[0] + '</thead>'
        '<tbody>' + ''.join(rows[1:]) + '</tbody>'
        '</table>'
    )


# ============================================================
# 同步逻辑
# ============================================================

def build_and_sync_doc(doc_token, metadata, config, diff=None, is_create=False):
    """构建文档内容并同步到飞书

    Args:
        doc_token: 文档 token（create 模式下为空，由 create 返回）
        metadata: 元数据 dict
        config: 配置 dict
        diff: 可选的 diff 报告
        is_create: True=创建新文档, False=覆盖已有文档

    Returns:
        (success: bool, doc_token: str, doc_url: str)
    """
    tables = metadata.get("tables", {})
    tables_list = sorted(tables.items())  # 按表名排序
    total_tables = len(tables_list)
    total_cols = sum(len(t.get("columns", [])) for _, t in tables_list)
    sync_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    db_info = config.get("database", {})

    print("=" * 60)
    print(f"{'创建' if is_create else '重建'}飞书文档")
    print(f"  表数: {total_tables}, 字段数: {total_cols}")
    print(f"  同步时间: {sync_time}")
    print("=" * 60)

    # ---- Step 1: 创建/覆盖文档（标题 + 元信息 + 第一批总览） ----
    overview_batch_size = 300
    first_batch = tables_list[:overview_batch_size]

    initial_xml = (
        f'<title>数据库表结构文档</title>'
        f'<callout emoji="📋" background-color="light-blue" border-color="blue">'
        f'<p><b>数据库类型：</b>{escape_xml(db_info.get("type", "").upper())}</p>'
        f'<p><b>描述：</b>{escape_xml(db_info.get("description", ""))}</p>'
        f'<p><b>表数量：</b>{total_tables}　　<b>字段总数：</b>{total_cols}</p>'
        f'<p><b>同步时间：</b>{sync_time}</p>'
        f'</callout>'
        f'<h1>表结构总览</h1>'
        + generate_overview_table_xml(first_batch, start_seq=1)
    )

    if is_create:
        print("\n[1/4] 创建文档...")
        result = call_lark_cli(
            ["docs", "+create", "--content", "-", "--as", "user"],
            stdin_content=initial_xml,
        )
    else:
        print("\n[1/4] 覆盖文档内容...")
        result = call_lark_cli(
            ["docs", "+update", "--doc", doc_token,
             "--command", "overwrite", "--content", "-", "--as", "user"],
            stdin_content=initial_xml,
        )

    if not result or not result.get("ok"):
        print("  文档写入失败!")
        return False, doc_token, ""

    if is_create:
        doc_info = result.get("data", {}).get("document", {})
        doc_token = doc_info.get("document_id", "")
        doc_url = doc_info.get("url", "")
        print(f"  文档创建成功: {doc_url}")
    else:
        doc_url = config.get("feishu", {}).get("doc_url", "")
        print(f"  文档覆盖成功")

    # ---- Step 2: 追加剩余总览批次 ----
    total_overview_batches = (total_tables + overview_batch_size - 1) // overview_batch_size
    if total_overview_batches > 1:
        print(f"\n[2/4] 追加表结构总览（{total_overview_batches - 1} 个剩余批次）...")
    else:
        print(f"\n[2/4] 表结构总览已完成（单批次）")

    for i in range(overview_batch_size, total_tables, overview_batch_size):
        batch = tables_list[i:i + overview_batch_size]
        batch_num = i // overview_batch_size + 1
        print(f"  总览批次 {batch_num + 1}/{total_overview_batches} ({len(batch)} 条)...", end=" ", flush=True)

        xml = generate_overview_table_xml(batch, start_seq=i + 1)
        result = call_lark_cli(
            ["docs", "+update", "--doc", doc_token,
             "--command", "append", "--content", "-", "--as", "user"],
            stdin_content=xml,
        )
        if result and result.get("ok"):
            print("OK")
        else:
            print("FAILED")
            return False, doc_token, doc_url
        time.sleep(0.5)

    # ---- Step 3: 追加字段明细 ----
    print(f"\n[3/4] 追加字段明细...")

    # 先写入章节标题
    result = call_lark_cli(
        ["docs", "+update", "--doc", doc_token,
         "--command", "append", "--content", "-", "--as", "user"],
        stdin_content='<h1>字段明细</h1>',
    )
    if not result or not result.get("ok"):
        print("  字段明细标题写入失败")
        return False, doc_token, doc_url

    field_batch_size = 10  # 每批处理 10 张表（平衡速度和 API 超时）
    total_field_batches = (total_tables + field_batch_size - 1) // field_batch_size

    for i in range(0, total_tables, field_batch_size):
        batch = tables_list[i:i + field_batch_size]
        batch_num = i // field_batch_size + 1
        print(f"  字段批次 {batch_num}/{total_field_batches} ({len(batch)} 张表)...", end=" ", flush=True)

        xml_parts = []
        for table_name, table_info in batch:
            xml_parts.append(generate_field_detail_xml(table_name, table_info))

        xml = ''.join(xml_parts)
        result = call_lark_cli(
            ["docs", "+update", "--doc", doc_token,
             "--command", "append", "--content", "-", "--as", "user"],
            stdin_content=xml,
        )
        if result and result.get("ok"):
            print("OK")
        else:
            print("FAILED")
            return False, doc_token, doc_url
        time.sleep(0.5)

    # ---- Step 4: 追加变更日志 ----
    print(f"\n[4/4] 追加变更日志...")
    changelog_xml = generate_changelog_xml(diff, sync_time)
    result = call_lark_cli(
        ["docs", "+update", "--doc", doc_token,
         "--command", "append", "--content", "-", "--as", "user"],
        stdin_content=changelog_xml,
    )
    if result and result.get("ok"):
        print("  OK")
    else:
        print("  FAILED (非致命)")

    print("\n" + "=" * 60)
    print(f"{'创建' if is_create else '重建'}完成!")
    print(f"  飞书文档: {doc_url}")
    print("=" * 60)
    return True, doc_token, doc_url


def initial_sync(config, config_path, metadata_path):
    """初始全量同步 - 创建新文档"""
    with open(metadata_path, "r", encoding="utf-8") as f:
        metadata = json.load(f)

    success, doc_token, doc_url = build_and_sync_doc(
        "", metadata, config, diff=None, is_create=True
    )

    if success and doc_token:
        # 保存 doc_token 到配置
        config.setdefault("feishu", {})["doc_token"] = doc_token
        config["feishu"]["doc_url"] = doc_url
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        print(f"\n  配置已更新: {config_path}")

    return success


def rebuild_sync(config, config_path, metadata_path, diff_path=None):
    """重建同步 - 覆盖已有文档"""
    doc_token = config.get("feishu", {}).get("doc_token", "")
    if not doc_token:
        print("ERROR: 配置中未找到 doc_token，请先执行 --initial", file=sys.stderr)
        return False

    with open(metadata_path, "r", encoding="utf-8") as f:
        metadata = json.load(f)

    diff = None
    if diff_path and os.path.exists(diff_path):
        with open(diff_path, "r", encoding="utf-8") as f:
            diff = json.load(f)

    success, doc_token, doc_url = build_and_sync_doc(
        doc_token, metadata, config, diff=diff, is_create=False
    )

    if success:
        # 更新配置中的同步时间
        config.setdefault("feishu", {})["last_sync"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)

    return success


# ============================================================
# 主入口
# ============================================================

def main():
    parser = argparse.ArgumentParser(description="飞书文档同步脚本（Excel 风格）")
    parser.add_argument("--config", required=True, help="配置文件路径 (sync_config.json)")
    parser.add_argument("--metadata", help="元数据 JSON 路径")
    parser.add_argument("--diff", help="差异报告 JSON 路径（rebuild 时可选，用于变更日志）")
    parser.add_argument("--initial", action="store_true", help="初始全量同步（创建新文档）")
    parser.add_argument("--rebuild", action="store_true", help="重建同步（覆盖已有文档）")

    args = parser.parse_args()

    config_path = os.path.abspath(args.config)
    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    if args.initial:
        if not args.metadata:
            print("ERROR: --initial 模式需要 --metadata 参数", file=sys.stderr)
            sys.exit(1)
        success = initial_sync(config, config_path, args.metadata)
    elif args.rebuild:
        if not args.metadata:
            print("ERROR: --rebuild 模式需要 --metadata 参数", file=sys.stderr)
            sys.exit(1)
        success = rebuild_sync(config, config_path, args.metadata, args.diff)
    else:
        print("ERROR: 需要 --initial 或 --rebuild 参数", file=sys.stderr)
        sys.exit(1)

    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
