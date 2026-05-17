#!/usr/bin/env python3
"""批量下载飞书审批附件。

从 Excel 表格中读取审批实例 ID，获取审批详情，下载指定节点/字段的附件，
按审批编号（serial_number）组织到文件夹中。
"""

import argparse
import concurrent.futures
import json
import os
import re
import subprocess
import sys
import time
import urllib.request
from pathlib import Path
from urllib.parse import parse_qs, urlparse, unquote

try:
    import openpyxl
except ImportError:
    sys.exit("需要 openpyxl 库。请执行: pip3 install openpyxl")


def extract_instance_ids(xlsx_path, column_letter="A"):
    """从 Excel 第一列的超链接中提取审批实例 ID。

    支持两种格式：
    1. 超链接包含 instanceId=xxx 参数
    2. 纯文本 instanceId
    """
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.active
    instance_ids = []

    for row_idx, row in enumerate(ws.iter_rows(min_col=1, max_col=1, values_only=False), start=1):
        cell = row[0]
        instance_id = None

        # 优先从超链接提取
        if cell.hyperlink:
            url = cell.hyperlink.target or ""
            parsed = urlparse(url)
            params = parse_qs(parsed.query)
            # instanceId 可能在 query 中
            if "instanceId" in params:
                instance_id = params["instanceId"][0]
            # 也可能在 path 中
            if not instance_id:
                match = re.search(r'instanceId=([\d]+)', url)
                if match:
                    instance_id = match.group(1)
            if not instance_id:
                match = re.search(r'instanceId=([\d]+)', unquote(url))
                if match:
                    instance_id = match.group(1)

        # 如果没有超链接，尝试从文本内容提取
        if not instance_id and cell.value:
            text = str(cell.value)
            # 纯数字 instanceId
            if re.match(r'^\d{10,}$', text.strip()):
                instance_id = text.strip()
            else:
                # 从 URL 文本中提取
                match = re.search(r'instanceId=([\d]+)', text)
                if match:
                    instance_id = match.group(1)

        if instance_id:
            instance_ids.append((row_idx, instance_id))
        elif cell.value:
            print(f"[WARN] 第 {row_idx} 行无法提取 instanceId: {str(cell.value)[:80]}")

    wb.close()
    return instance_ids


def fetch_approval_detail(instance_code):
    """调用 lark-cli 获取审批实例详情。返回 JSON 数据或错误信息。"""
    try:
        result = subprocess.run(
            [
                "lark-cli", "approval", "instances", "get",
                "--params", json.dumps({"instance_code": instance_code}),
                "--format", "json",
            ],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if result.returncode != 0:
            return None, f"lark-cli 返回错误: {result.stderr.strip()[:200]}"

        data = json.loads(result.stdout)
        if not data.get("ok", False):
            return None, f"API 错误: {data.get('error', {}).get('msg', 'Unknown error')}"

        return data.get("data", data), None
    except subprocess.TimeoutExpired:
        return None, "请求超时"
    except json.JSONDecodeError as e:
        return None, f"JSON 解析错误: {e}"
    except Exception as e:
        return None, str(e)


def parse_form_attachments(form_str):
    """解析 form JSON 字符串，提取所有附件类型 widget 的文件列表。

    返回: {widget_name: [{url, title, file_size, type}, ...], ...}
    """
    if not form_str:
        return {}
    try:
        form_data = json.loads(form_str)
    except (json.JSONDecodeError, TypeError):
        return {}

    result = {}
    widgets = form_data if isinstance(form_data, list) else [form_data]

    for widget in widgets:
        if not isinstance(widget, dict):
            continue
        if widget.get("type") == "attachment":
            name = widget.get("name") or widget.get("custom_id") or "unknown"
            files = widget.get("value", [])
            if isinstance(files, list) and files:
                result[name] = files

    return result


def find_attachments(data, form_fields=None, operation_nodes=None, include_comments=False):
    """从审批详情中提取匹配的附件。

    Args:
        data: 审批实例详情 JSON
        form_fields: 表单字段名称过滤。None=跳过表单, []="ALL"=全部字段, ["名称"]=指定字段
        operation_nodes: 审批节点过滤。None=跳过, []="ALL"=全部节点, ["名称"]=指定节点
        include_comments: 是否包含评论附件

    Returns: {source_label: [{url, title, file_size, type}, ...], ...}
    """
    attachments = {}

    # 1. 表单字段附件
    if form_fields is not None:
        form_str = data.get("form", "")
        if form_str:
            form_attachments = parse_form_attachments(form_str)
            for field_name, files in form_attachments.items():
                if not form_fields or field_name in form_fields:  # [] = all
                    attachments[f"表单-{field_name}"] = files

    # 2. 审批动态附件
    if operation_nodes is not None:
        records = data.get("operation_records", [])
        for record in records:
            if not isinstance(record, dict):
                continue
            node_name = record.get("node_name", "")
            files = record.get("files", [])
            if files and (not operation_nodes or "ALL" in operation_nodes or node_name in operation_nodes):
                label = f"动态-{node_name or '未命名节点'}"
                # 同一节点的文件合并
                if label in attachments:
                    attachments[label].extend(files)
                else:
                    attachments[label] = list(files)

    # 3. 评论附件
    if include_comments:
        comments = data.get("comments", [])
        for comment in comments:
            if not isinstance(comment, dict):
                continue
            files = comment.get("files", [])
            if files:
                label = f"评论-{comment.get('user_id', 'unknown')}"
                if label in attachments:
                    attachments[label].extend(files)
                else:
                    attachments[label] = list(files)

    return attachments


def download_file(url, dest_path, timeout=120):
    """下载单个文件，返回 (success, error_msg)。"""
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            content = resp.read()
        os.makedirs(os.path.dirname(dest_path), exist_ok=True)
        with open(dest_path, "wb") as f:
            f.write(content)
        return True, None
    except Exception as e:
        return False, str(e)


def sanitize_filename(name):
    """清理文件名，移除不合法字符。"""
    return re.sub(r'[<>:"/\\|?*]', "_", name)


def download_attachment(url, dest_dir, filename, idx=0):
    """下载单个附件到指定目录，处理重名。"""
    filename = sanitize_filename(filename or f"attachment_{idx}")
    base, ext = os.path.splitext(filename)
    dest = os.path.join(dest_dir, filename)
    counter = 1
    while os.path.exists(dest):
        dest = os.path.join(dest_dir, f"{base}_{counter}{ext}")
        counter += 1
    return download_file(url, dest)


def process_instance(args):
    """处理单个审批实例：获取详情 -> 下载附件。返回结果摘要。"""
    row_idx, instance_code = args
    concurrency = getattr(process_instance, "_concurrency", 5)
    form_fields = getattr(process_instance, "_form_fields", None)
    operation_nodes = getattr(process_instance, "_operation_nodes", None)
    include_comments = getattr(process_instance, "_include_comments", False)
    output_dir = getattr(process_instance, "_output_dir", ".")

    result = {
        "row": row_idx,
        "instance_code": instance_code,
        "serial_number": "UNKNOWN",
        "files_downloaded": 0,
        "files_failed": 0,
        "errors": [],
    }

    # 获取审批详情
    data, error = fetch_approval_detail(instance_code)
    if error:
        result["errors"].append(error)
        return result

    serial_number = data.get("serial_number", "UNKNOWN")
    result["serial_number"] = serial_number

    # 查找附件
    attachments = find_attachments(data, form_fields, operation_nodes, include_comments)
    if not attachments:
        result["errors"].append("未找到匹配的附件")
        return result

    # 下载附件
    dest_dir = os.path.join(output_dir, sanitize_filename(serial_number))
    os.makedirs(dest_dir, exist_ok=True)

    for source_label, files in attachments.items():
        source_dir = os.path.join(dest_dir, sanitize_filename(source_label))
        for i, file_info in enumerate(files):
            url = file_info.get("url", "")
            title = file_info.get("title", f"attachment_{i}")
            if not url:
                result["errors"].append(f"{source_label}/{title}: 无下载 URL")
                result["files_failed"] += 1
                continue
            success, err = download_attachment(url, source_dir, title, i)
            if success:
                result["files_downloaded"] += 1
            else:
                result["files_failed"] += 1
                result["errors"].append(f"{source_label}/{title}: {err}")

    return result


def main():
    parser = argparse.ArgumentParser(
        description="批量下载飞书审批附件",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  # 下载所有表单字段、所有审批动态、评论的附件
  %(prog)s --xlsx 审批清单.xlsx --output ./downloads --form-fields ALL --operation-nodes ALL --comments

  # 只下载"发票"和"合同"表单字段 + "财务审批"节点的附件
  %(prog)s --xlsx 审批清单.xlsx --output ./downloads --form-fields 发票,合同 --operation-nodes 财务审批

  # 只下载审批动态中所有节点的附件
  %(prog)s --xlsx 审批清单.xlsx --output ./downloads --operation-nodes ALL
        """,
    )
    parser.add_argument("--xlsx", required=True, help="包含审批链接的 Excel 文件路径")
    parser.add_argument("--output", default="./attachments", help="输出目录 (默认: ./attachments)")
    parser.add_argument(
        "--form-fields",
        help="表单字段名称，逗号分隔 (空=不下载, ALL=全部字段)",
    )
    parser.add_argument(
        "--operation-nodes",
        help="审批节点名称，逗号分隔 (空=不下载, ALL=全部节点)",
    )
    parser.add_argument("--comments", action="store_true", help="下载评论附件")
    parser.add_argument("--concurrency", type=int, default=5, help="并发数 (默认: 5)")
    parser.add_argument("--delay", type=float, default=0.5, help="单条请求间隔秒数 (默认: 0.5)")
    parser.add_argument("--instance-id-column", default="A", help="实例ID所在列 (默认: A)")
    parser.add_argument(
        "--dry-run", action="store_true", help="仅解析和展示，不实际下载"
    )

    args = parser.parse_args()

    # 解析过滤参数
    # None = 用户未指定 = 跳过；[] = ALL = 全部；非空列表 = 指定名称
    form_fields = None
    if args.form_fields:
        raw = args.form_fields.strip()
        if raw.upper() == "ALL":
            form_fields = []  # [] = 全部字段
        else:
            form_fields = [f.strip() for f in raw.split(",") if f.strip()]

    operation_nodes = None
    if args.operation_nodes:
        raw = args.operation_nodes.strip()
        if raw.upper() == "ALL":
            operation_nodes = []  # [] = 全部节点
        else:
            operation_nodes = [n.strip() for n in raw.split(",") if n.strip()]

    if form_fields is None and operation_nodes is None and not args.comments:
        parser.error("至少指定 --form-fields、--operation-nodes 或 --comments 之一")

    # 提取实例 ID
    print(f"正在解析 Excel: {args.xlsx}")
    instance_ids = extract_instance_ids(args.xlsx, args.instance_id_column)
    print(f"找到 {len(instance_ids)} 个审批实例")
    if not instance_ids:
        print("未找到任何审批实例 ID，退出。")
        sys.exit(1)

    if args.dry_run:
        print("\n[Dry-run] 预览模式，不执行实际操作。")
        for row_idx, instance_id in instance_ids:
            print(f"  行 {row_idx}: {instance_id}")
        print(f"\n输出目录: {args.output}")
        def _label(val):
            if val is None: return "跳过"
            if not val: return "全部"
            return ", ".join(val)
        print(f"表单字段: {_label(form_fields)}")
        print(f"审批节点: {_label(operation_nodes)}")
        print(f"评论附件: {'是' if args.comments else '否'}")
        return

    # 设置全局参数给工作线程
    process_instance._concurrency = args.concurrency
    process_instance._form_fields = form_fields
    process_instance._operation_nodes = operation_nodes
    process_instance._include_comments = args.comments
    process_instance._output_dir = args.output

    os.makedirs(args.output, exist_ok=True)

    # 并发处理
    total_downloaded = 0
    total_failed = 0
    error_log = []
    success_list = []
    start_time = time.time()

    print(f"\n开始处理，并发数: {args.concurrency}")
    print(f"输出目录: {os.path.abspath(args.output)}\n")

    with concurrent.futures.ThreadPoolExecutor(max_workers=args.concurrency) as executor:
        future_map = {}
        for i, (row_idx, instance_id) in enumerate(instance_ids):
            future = executor.submit(process_instance, (row_idx, instance_id))
            future_map[future] = (row_idx, instance_id)
            # 提交间隔，避免瞬间大量请求
            if i > 0 and i % args.concurrency == 0:
                time.sleep(args.delay)

        completed = 0
        for future in concurrent.futures.as_completed(future_map):
            completed += 1
            try:
                r = future.result()
            except Exception as e:
                row_idx, instance_id = future_map[future]
                r = {
                    "row": row_idx,
                    "instance_code": instance_id,
                    "serial_number": "ERROR",
                    "files_downloaded": 0,
                    "files_failed": 0,
                    "errors": [str(e)],
                }

            total_downloaded += r["files_downloaded"]
            total_failed += r["files_failed"]

            # 进度输出
            progress = f"[{completed}/{len(instance_ids)}]"
            if r["errors"]:
                error_log.append(r)
                error_count = len(r["errors"])
                print(f"{progress} 行{r['row']} {r['serial_number']}: {r['files_downloaded']} 成功, {r['files_failed']} 失败 ({error_count} 个错误)")
            else:
                success_list.append(r)
                print(f"{progress} 行{r['row']} {r['serial_number']}: {r['files_downloaded']} 个文件")

    # 汇总报告
    elapsed = time.time() - start_time
    print(f"\n{'='*60}")
    print(f"处理完毕。耗时 {elapsed:.1f}s")
    print(f"审批单总数: {len(instance_ids)}")
    print(f"成功: {len(success_list)} 个审批单, 失败: {len(error_log)} 个审批单")
    print(f"文件下载: {total_downloaded} 成功, {total_failed} 失败")
    print(f"输出目录: {os.path.abspath(args.output)}")

    # 写入错误日志
    if error_log:
        log_path = os.path.join(args.output, "download_errors.log")
        with open(log_path, "w", encoding="utf-8") as f:
            f.write(f"# 下载错误日志 ({time.strftime('%Y-%m-%d %H:%M:%S')})\n\n")
            for r in error_log:
                f.write(f"## 行{r['row']} | {r['serial_number']} | {r['instance_code']}\n")
                for err in r["errors"]:
                    f.write(f"  - {err}\n")
                f.write("\n")
        print(f"错误日志: {os.path.abspath(log_path)}")
        sys.exit(1 if total_downloaded == 0 else 0)


if __name__ == "__main__":
    main()
