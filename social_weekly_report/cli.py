"""CLI for social-weekly-report."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .core import (
    DataError,
    GroupingError,
    build_groups,
    compute_platform_stats,
    load_groups,
    load_input,
)
from .report import build_excel


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="social-weekly-report",
        description="按外部 groups.json 显式映射生成跨平台（视频号/小红书/抖音）周报 Excel，并校验分组完整性与重复分配。",
    )
    p.add_argument("--input", required=True, help="本期数据 input.json 路径")
    p.add_argument("--groups", required=True, help="跨平台分组映射 groups.json 路径")
    p.add_argument("--out", required=True, help="输出的 Excel (.xlsx) 路径")
    p.add_argument("--prev-input", default=None, help="可选：上一周期同格式 JSON，用于输出环比指标")
    p.add_argument("--strict", action="store_true", help="严格模式：只要有未在 groups.json 中分组的作品就报错退出")
    p.add_argument("--summary", default=None, help="可选：将核对摘要与统计结果写入指定 JSON 路径")
    return p


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    args = build_parser().parse_args(argv)
    try:
        dataset = load_input(args.input)
        groups_cfg = load_groups(args.groups)
        records, audit_summary = build_groups(dataset, groups_cfg, strict=args.strict)
        stats = compute_platform_stats(dataset)
        prev = load_input(args.prev_input) if args.prev_input else None
        excel_info = build_excel(args.out, dataset, records, audit_summary, stats, prev)
    except (DataError, GroupingError) as exc:
        print(f"数据/分组错误：{exc}", file=sys.stderr)
        return 2
    except (OSError, ValueError, KeyError) as exc:
        print(f"运行错误：{exc}", file=sys.stderr)
        return 2

    payload = {
        "audit": audit_summary,
        "period_stats": stats,
        "excel": excel_info,
    }
    print(f"已生成 Excel：{excel_info['out_path']}")
    print(f"分组数：{audit_summary['group_count']}（配置 {audit_summary['configured_group_count']} + 未分组自动保留 "
          f"{audit_summary['unmapped_count']}），输入作品 {audit_summary['total_input_works']} 条")
    for r in stats:
        print(f"  {r['platform']}：周期发布 {r['count']} 条，曝光 {r['exposure']:,}，爆款 {r['viral_count']}，净涨粉 {r['net_follows']}")
    if audit_summary["unmapped_count"]:
        print("提醒：有未分组作品已自动保留在「内容明细」末尾（橙色底纹）。如需零容忍请加 --strict。")

    if args.summary:
        sp = Path(args.summary).expanduser()
        sp.parent.mkdir(parents=True, exist_ok=True)
        sp.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"摘要 JSON：{sp}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
