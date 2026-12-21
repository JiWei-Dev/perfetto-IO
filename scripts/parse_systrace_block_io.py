#!/usr/bin/env python3
"""
AI-trace 步骤2 专用脚本: 从 systrace / ftrace 文本格式 trace 提取 Block IO 事件

适用范围:
  非 perfetto 二进制、而是 ftrace 文本输出的 trace（由
  /sys/kernel/debug/tracing/trace 导出或 systrace 文本），例如:
    trace/io_trace_周日022606_000213

  事件行格式:
    <comm>-<tid> ( <tgid>) [<cpu>] <flags> <秒.微秒>: block_rq_<类型>: <args>

  以本仓库 trace 为例:
    SettingsProvide-1527 ( 1291) [002] ...1. 3087.318274: block_rq_insert: 179,0 WS 20480 () 17323904 + 40 rt,4 [SettingsProvide]
    kworker/2:2H-10293   (10293) [002] ..... 3087.319033: block_rq_issue: 179,0 WS 20480 () 17323904 + 40 rt,4 [kworker/2:2H]
    <idle>-0             (-------) [002] ..s1. 3087.325622: block_rq_complete: 179,0 WS () 17323904 + 40 rt,4 [0]

输出与 parse_block_io.py（perfetto 路径）完全一致的 16 列结构:
  out/<trace名称>/<trace名称>_block_io.xlsx
  Sheet: 「全部 IO」「时间范围 IO」
后续步骤 4-9 可直接复用该表格。

用法:
  python scripts\\parse_systrace_block_io.py --trace io_trace_周日022606_000213
  python scripts\\parse_systrace_block_io.py --trace trace\\io_trace_周日022606_000213 --start 3087.3 --end 3275.8
"""

import os
import sys
import re
import glob
import argparse
from decimal import Decimal

from openpyxl import Workbook

from config_loader import load_config
from parse_block_io import write_sheets

# trace 行前缀: comm-tid (tgid) [cpu] flags timestamp: event: args
LINE_RE = re.compile(
    r"^\s*(?P<comm>.+?)-(?P<tid>\d+)\s+"
    r"\(\s*(?P<tgid>\d+|-+)\s*\)\s+"
    r"\[\s*(?P<cpu>\d+)\]\s+"
    r"\S+\s+"
    r"(?P<ts>\d+\.\d+):\s+"
    r"(?P<event>[A-Za-z0-9_]+):\s*"
    r"(?P<args>.*?)\s*$"
)

# block_rq_* 事件参数:
#   新内核 (含 bytes / ioprio): 179,0 WS 20480 () 17323904 + 40 rt,4 [comm 或 error]
#   旧内核 (无 bytes / ioprio): 8,0  WS () 123 + 8 [comm 或 error]
ARGS_RE = re.compile(
    r"^(?P<dev>\d+,\d+)\s+(?P<rwbs>[A-Za-z]+)"
    r"(?:\s+(?P<bytes>\d+))?"
    r"\s+\((?P<cmd>[^)]*)\)\s+"
    r"(?P<sector>\d+)\s*\+\s*(?P<nr_sector>\d+)"
    r"(?:\s+(?P<prio>[^\s\[]+))?"
    r"\s+\[(?P<tail>.*)\]\s*$"
)

BLOCK_EVENTS = ("block_rq_insert", "block_rq_issue", "block_rq_complete")

# 与 parse_block_io.build_sql 输出列名一致, 复用 build_row_values / write_sheets
RAW_HEADERS = [
    "process_name", "pid", "tid", "thread_name", "ts", "cpu", "trace_event",
    "device", "sector", "nr_sector", "bytes_val", "rwbs", "comm", "cmd", "error",
]


def get_project_root():
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def ts_to_ns(ts_str):
    """'3087.318274' 秒 -> 3087318274000 纳秒 (十进制精确换算, 补齐到 ns)"""
    return int(Decimal(ts_str) * Decimal(1_000_000_000))


def parse_block_args(event, args):
    """解析 block_rq_* 事件冒号后的参数部分, 不匹配返回 None。"""
    m = ARGS_RE.match(args)
    if not m:
        return None
    is_complete = event == "block_rq_complete"
    tail = m.group("tail").strip()
    return {
        "device": m.group("dev").replace(",", ":"),
        "rwbs": m.group("rwbs"),
        "bytes": m.group("bytes") or "",
        "cmd": m.group("cmd").strip(),
        "sector": m.group("sector"),
        "nr_sector": m.group("nr_sector"),
        # insert/issue 行末 [comm] 是发起/执行任务名; complete 行末 [error] 是错误码
        "comm": "" if is_complete else tail,
        "error": tail if is_complete else "",
    }


def resolve_process_name(tid, tgid, thread_comm, args_comm, main_names, fallback_names):
    """还原 (进程 PID, IO 进程名称, 线程名称), 对齐 perfetto process/thread 表语义。

    - tid == tgid 的主线程 comm 视为进程名;
    - 主线程未在 trace 中出现时, 回退到该 tgid 首次出现的 comm;
    - <idle>-0 (-------) 对齐 perfetto 的 <kernel>/0/0/swapper。
    """
    if tgid.isdigit():
        pid = tgid
        proc_name = main_names.get(tgid) or fallback_names.get(tgid) or args_comm or thread_comm
        return pid, proc_name, thread_comm
    if tid == "0":
        return "0", "<kernel>", "swapper"
    # 无 tgid 的非 idle 线程 (极少见): 无法还原进程, pid 留空
    proc_name = main_names.get(tid) or fallback_names.get(tid) or thread_comm
    return "", proc_name, thread_comm


def parse_trace_file(trace_file):
    """单遍扫描 ftrace 文本, 返回 (rows, stats, time_span)。

    rows 为 RAW_HEADERS 对应顺序的列表, 已按时间升序排列。
    """
    main_names = {}       # tgid -> 主线程 (tid == tgid) comm
    fallback_names = {}   # tgid -> 首个出现的 comm (兜底)
    raw_events = []
    stats = {"lines": 0, "ftrace_lines": 0, "unparsed_block": 0}
    for ev in BLOCK_EVENTS:
        stats[ev] = 0

    with open(trace_file, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            stats["lines"] += 1
            m = LINE_RE.match(line)
            if not m:
                if "block_rq_" in line:
                    stats["unparsed_block"] += 1
                continue
            stats["ftrace_lines"] += 1

            tid = m.group("tid")
            tgid = m.group("tgid")
            comm = m.group("comm").strip()

            if tgid.isdigit():
                if tid == tgid:
                    main_names.setdefault(tgid, comm)
                fallback_names.setdefault(tgid, comm)

            event = m.group("event")
            if event not in BLOCK_EVENTS:
                continue

            parsed = parse_block_args(event, m.group("args"))
            if parsed is None:
                stats["unparsed_block"] += 1
                continue
            stats[event] += 1

            raw_events.append({
                "tid": tid,
                "tgid": tgid,
                "thread_comm": comm,
                "ts_ns": ts_to_ns(m.group("ts")),
                "cpu": str(int(m.group("cpu"))),
                "event": event,
                **parsed,
            })

    # 与 perfetto SQL 的 ORDER BY e.ts 对齐
    raw_events.sort(key=lambda r: r["ts_ns"])

    rows = []
    for rec in raw_events:
        pid, proc_name, thread_name = resolve_process_name(
            rec["tid"], rec["tgid"], rec["thread_comm"], rec["comm"],
            main_names, fallback_names,
        )
        rows.append([
            proc_name,
            pid,
            rec["tid"],
            thread_name,
            str(rec["ts_ns"]),
            rec["cpu"],
            rec["event"],
            rec["device"],
            rec["sector"],
            rec["nr_sector"],
            rec["bytes"],
            rec["rwbs"],
            rec["comm"],
            rec["cmd"],
            rec["error"],
        ])

    ts_list = [r["ts_ns"] for r in raw_events]
    time_span = (min(ts_list), max(ts_list)) if ts_list else (None, None)
    return rows, stats, time_span


def resolve_trace_files(project_root, trace_arg):
    """解析要处理的 trace 文件列表。--trace 支持文件名 (trace/ 下) 或任意路径。"""
    trace_dir = os.path.join(project_root, "trace")
    if trace_arg:
        candidates = [
            trace_arg,
            os.path.join(trace_dir, os.path.basename(trace_arg)),
            os.path.join(project_root, trace_arg),
        ]
        for cand in candidates:
            if os.path.isfile(cand):
                return [os.path.abspath(cand)]
        return None

    # 未指定 --trace: 自动发现 trace/ 下非 perfetto 二进制的文本 trace
    files = []
    if os.path.isdir(trace_dir):
        for name in sorted(os.listdir(trace_dir)):
            path = os.path.join(trace_dir, name)
            if not os.path.isfile(path) or name.startswith("."):
                continue
            if name.lower().endswith((".perfetto-trace", ".perfetto")):
                continue
            files.append(path)
    return files


def parse_args():
    parser = argparse.ArgumentParser(description="解析 systrace/ftrace 文本 trace 中的 Block IO 事件")
    parser.add_argument(
        "--trace", type=str, default=None,
        help="指定 systrace 文本 trace（文件名或完整路径，如 io_trace_周日022606_000213）；不指定则处理 trace/ 下非 perfetto 文件"
    )
    parser.add_argument(
        "--start-ns", type=float, default=None,
        help="时间范围起始时间（纳秒）"
    )
    parser.add_argument(
        "--end-ns", type=float, default=None,
        help="时间范围结束时间（纳秒）"
    )
    parser.add_argument(
        "--start", type=float, default=None,
        help="时间范围起始时间（秒），例如 3087.3"
    )
    parser.add_argument(
        "--end", type=float, default=None,
        help="时间范围结束时间（秒），例如 3275.8"
    )
    parser.add_argument(
        "--timeout", type=int, default=900,
        help="兼容主控步骤2参数（文本解析无子进程超时，仅保留接口一致）"
    )
    parser.add_argument(
        "--time-range-only", action="store_true", default=None,
        help="只保留指定时间范围 [start-buffer, end+buffer] 内的 IO 作为「全部 IO」"
    )
    parser.add_argument(
        "--buffer-s", type=float, default=None,
        help="'全部 IO' 相对目标时间范围前后扩展的秒数（默认 3.0，仅 time-range-only 生效）"
    )
    return parser.parse_args()


def main():
    args = parse_args()

    cfg = load_config()
    block_cfg = cfg.get("parse_block_io", {})

    # 时间范围优先级: CLI 参数 > config/default.json 的 parse_block_io > 全量
    range_from_cli = args.start_ns is not None or args.start is not None \
        or args.end_ns is not None or args.end is not None

    if args.start_ns is not None:
        args.start = args.start_ns / 1_000_000_000.0
    elif args.start is None:
        start_ns_cfg = block_cfg.get("start_ns")
        if start_ns_cfg not in (None, ""):
            args.start = start_ns_cfg / 1_000_000_000.0
        else:
            args.start = block_cfg.get("start") or None

    if args.end_ns is not None:
        args.end = args.end_ns / 1_000_000_000.0
    elif args.end is None:
        end_ns_cfg = block_cfg.get("end_ns")
        if end_ns_cfg not in (None, ""):
            args.end = end_ns_cfg / 1_000_000_000.0
        else:
            args.end = block_cfg.get("end") or None

    if (args.start is None) != (args.end is None):
        print("[错误] --start 和 --end 必须同时指定")
        sys.exit(1)
    if args.start is not None and args.start >= args.end:
        print("[错误] --start 必须小于 --end")
        sys.exit(1)

    start_ns = int(args.start * 1_000_000_000) if args.start is not None else None
    end_ns = int(args.end * 1_000_000_000) if args.end is not None else None

    if args.time_range_only is None:
        args.time_range_only = bool(block_cfg.get("time_range_only", False))
    if args.buffer_s is None:
        args.buffer_s = float(block_cfg.get("buffer_s", 3.0))

    project_root = get_project_root()
    out_dir = os.path.join(project_root, "out")

    trace_files = resolve_trace_files(project_root, args.trace)
    if trace_files is None:
        print(f"[错误] 未找到指定的 trace 文件: {args.trace}")
        sys.exit(1)
    if not trace_files:
        print(f"[提示] trace 目录下未找到 systrace/ftrace 文本 trace 文件: {os.path.join(project_root, 'trace')}")
        sys.exit(0)

    os.makedirs(out_dir, exist_ok=True)

    for trace_file in trace_files:
        trace_name = os.path.splitext(os.path.basename(trace_file))[0]
        if trace_name.endswith(".perfetto"):
            trace_name = trace_name[:-len(".perfetto")]

        trace_out_dir = os.path.join(out_dir, trace_name)
        os.makedirs(trace_out_dir, exist_ok=True)
        xlsx_output = os.path.join(trace_out_dir, f"{trace_name}_block_io.xlsx")

        print(f"[解析] {os.path.basename(trace_file)}")
        rows, stats, (span_min, span_max) = parse_trace_file(trace_file)

        print(f"  扫描 {stats['lines']} 行 (ftrace 行 {stats['ftrace_lines']})")
        print(f"  block 事件: insert={stats['block_rq_insert']}, issue={stats['block_rq_issue']}, "
              f"complete={stats['block_rq_complete']}")
        if stats["unparsed_block"]:
            print(f"  [警告] 有 {stats['unparsed_block']} 行 block_rq_* 无法解析, 已跳过")
        if not rows:
            print("[警告] 未解析到 block IO 事件，跳过")
            continue

        span_desc = f"[{span_min / 1e9:.6f}s, {span_max / 1e9:.6f}s]"
        print(f"  事件时间跨度: {span_desc} ({len(rows)} 条)")

        # 配置文件里的时间范围可能属于其它 trace；与当前 trace 无交集时忽略, 避免误生成空表
        if start_ns is not None and not range_from_cli and (end_ns < span_min or start_ns > span_max):
            print(f"  [警告] 配置时间范围 [{args.start:.3f}s, {args.end:.3f}s] 与当前 trace 时间跨度无交集，已忽略（输出全量）")
            start_ns = end_ns = None

        # 只保留缓冲范围 (等价于 perfetto SQL 层面按范围查询)
        buffer_start_ns = buffer_end_ns = None
        if args.time_range_only:
            if start_ns is None:
                print("  [警告] --time-range-only 需要同时指定 --start/--end，已回退为全量 IO")
            else:
                buffer_ns = int(args.buffer_s * 1_000_000_000)
                buffer_start_ns = start_ns - buffer_ns
                buffer_end_ns = end_ns + buffer_ns
                print(f"  仅保留缓冲时间范围 [{buffer_start_ns / 1e9:.3f}s, {buffer_end_ns / 1e9:.3f}s]"
                      f"（目标 [{args.start:.3f}s, {args.end:.3f}s] 前后各 {args.buffer_s:.1f}s）")

        def _row_ts(row):
            return int(row[RAW_HEADERS.index("ts")])

        if buffer_start_ns is not None:
            base_rows = [r for r in rows if buffer_start_ns <= _row_ts(r) <= buffer_end_ns]
        else:
            base_rows = rows

        wb = Workbook()
        write_sheets(wb, "全部 IO", RAW_HEADERS, base_rows)
        if buffer_start_ns is not None:
            print(f"  「全部 IO」= 缓冲范围 [{buffer_start_ns / 1e9:.3f}s, {buffer_end_ns / 1e9:.3f}s]（非全量 trace）")

        if start_ns is not None:
            filtered_rows = [r for r in rows if start_ns <= _row_ts(r) <= end_ns]
            if filtered_rows:
                write_sheets(wb, "时间范围 IO", RAW_HEADERS, filtered_rows)
                print(f"  时间范围 [{args.start:.3f}s, {args.end:.3f}s] 内匹配 {len(filtered_rows)} 条记录")
            else:
                ws_empty = wb.create_sheet(title="时间范围 IO")
                ws_empty.cell(row=1, column=1,
                              value=f"时间范围 [{args.start:.3f}s, {args.end:.3f}s] 内无匹配记录")
                print("  时间范围内无匹配记录")

        wb.save(xlsx_output)
        print(f"[完成] XLSX: {xlsx_output}")

    print("\n全部解析完成。")


if __name__ == "__main__":
    main()
