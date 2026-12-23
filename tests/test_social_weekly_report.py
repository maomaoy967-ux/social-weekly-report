from __future__ import annotations

import copy
import json
import shutil
from pathlib import Path

import openpyxl
import pytest

from social_weekly_report import (
    DataError,
    GroupingError,
    build_groups,
    build_excel,
    compare_periods,
    compute_platform_stats,
    load_groups,
    load_input,
)
from social_weekly_report.cli import main

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def copy_demo(tmp_path: Path, with_covers: bool = True) -> Path:
    d = tmp_path / "proj"
    d.mkdir()
    for name in ("demo_input.json", "demo_prev_input.json", "groups.json"):
        shutil.copyfile(EXAMPLES / name, d / name)
    if with_covers:
        import sys
        sys.path.insert(0, str(EXAMPLES))
        import make_demo_covers
        make_demo_covers.make_covers(d / "demo_input.json", d)
    return d


def test_demo_end_to_end_excel_and_embedded_covers(tmp_path: Path) -> None:
    d = copy_demo(tmp_path, with_covers=True)
    out_xlsx = tmp_path / "out" / "report.xlsx"
    summary_json = tmp_path / "out" / "summary.json"
    rc = main([
        "--input", str(d / "demo_input.json"),
        "--groups", str(d / "groups.json"),
        "--prev-input", str(d / "demo_prev_input.json"),
        "--out", str(out_xlsx),
        "--summary", str(summary_json),
    ])
    assert rc == 0
    assert out_xlsx.is_file()

    s = json.loads(summary_json.read_text(encoding="utf-8"))
    assert s["audit"]["unmapped_count"] == 0
    assert s["audit"]["complete_coverage"] is True

    wb = openpyxl.load_workbook(out_xlsx, data_only=True)
    assert wb.sheetnames == ["内容明细", "周期汇总", "封面", "说明"]

    # 31 input works -> 31 rows with platform names in column D (even with merged group cells).
    ws_pub = wb["内容明细"]
    plat_col_vals = [ws_pub.cell(r, 4).value for r in range(2, ws_pub.max_row + 1)]
    non_empty = [v for v in plat_col_vals if v in ("视频号", "小红书", "抖音")]
    total_input = s["audit"]["total_input_works"]
    assert len(non_empty) == total_input == 31

    # Sheet 2 must contain plain numbers readable with data_only=True (no formulas).
    ws_sum = wb["周期汇总"]
    assert ws_sum.cell(2, 6).value is not None and isinstance(ws_sum.cell(2, 6).value, int)
    # At least one cover image embedded per present platform work.
    ws_cov = wb["封面"]
    assert len(ws_cov._images) == total_input


def test_group_order_does_not_change_period_stats() -> None:
    raw = json.loads((EXAMPLES / "demo_input.json").read_text(encoding="utf-8"))
    from social_weekly_report.core import normalize_dataset
    ds1 = normalize_dataset(raw)
    ds2 = normalize_dataset(copy.deepcopy(raw))
    st1 = compute_platform_stats(ds1)
    # Reverse all input work lists: date-based period filter must stay identical.
    for p in ds2["works"]:
        ds2["works"][p] = list(reversed(ds2["works"][p]))
    st2 = compute_platform_stats(ds2)
    assert st1 == st2


def test_duplicate_assignment_rejected() -> None:
    ds = load_input(EXAMPLES / "demo_input.json")
    cfg = load_groups(EXAMPLES / "groups.json")
    bad = copy.deepcopy(cfg)
    bad[1]["items"]["xiaohongshu"] = bad[0]["items"]["xiaohongshu"]
    with pytest.raises(GroupingError, match="重复分配"):
        build_groups(ds, bad)


def test_unknown_id_and_unknown_platform_rejected() -> None:
    ds = load_input(EXAMPLES / "demo_input.json")
    cfg = load_groups(EXAMPLES / "groups.json")
    bad = copy.deepcopy(cfg)
    bad[0]["items"]["douyin"] = "dy-99999"
    with pytest.raises(GroupingError, match="不存在"):
        build_groups(ds, bad)

    bad_plat = copy.deepcopy(cfg)
    bad_plat[0]["items"]["weibo"] = "wb-1"
    with pytest.raises(GroupingError, match="未知平台"):
        build_groups(ds, bad_plat)


def test_unmapped_items_preserved_by_default_or_fail_in_strict(tmp_path: Path) -> None:
    d = copy_demo(tmp_path, with_covers=False)
    raw = json.loads((d / "demo_input.json").read_text(encoding="utf-8"))
    extra = copy.deepcopy(raw["works"]["xiaohongshu"][0])
    extra["id"] = "xhs-unmapped-1"
    extra["title"] = "漏写进分组表的新作品\x00\x0b"
    raw["works"]["xiaohongshu"].append(extra)
    (d / "demo_input.json").write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")

    rc_strict = main(["--input", str(d / "demo_input.json"), "--groups", str(d / "groups.json"),
                      "--out", str(tmp_path / "strict.xlsx"), "--strict"])
    assert rc_strict == 2
    assert not (tmp_path / "strict.xlsx").exists()

    rc_ok = main(["--input", str(d / "demo_input.json"), "--groups", str(d / "groups.json"),
                  "--out", str(tmp_path / "normal.xlsx")])
    assert rc_ok == 0
    wb = openpyxl.load_workbook(tmp_path / "normal.xlsx")
    ws = wb["内容明细"]
    texts = [str(ws.cell(r, 7).value or "") for r in range(1, ws.max_row + 1)]
    assert any("漏写进分组表的新作品" in t and "\x00" not in t for t in texts)


def test_missing_favorites_and_approximate_numbers(tmp_path: Path) -> None:
    raw = json.loads((EXAMPLES / "demo_input.json").read_text(encoding="utf-8"))
    from social_weekly_report.core import normalize_dataset
    raw["works"]["xiaohongshu"][0]["favorites"] = "页面未显示"
    ds = normalize_dataset(raw)
    cfg = load_groups(EXAMPLES / "groups.json")
    recs, audit = build_groups(ds, cfg)
    out = tmp_path / "fav.xlsx"
    stats = compute_platform_stats(ds)
    build_excel(out, ds, recs, audit, stats)
    wb = openpyxl.load_workbook(out)
    ws = wb["内容明细"]
    fav_col = [ws.cell(r, 12).value for r in range(2, ws.max_row + 1)]
    assert "页面未显示" in fav_col

    raw["works"]["douyin"][0]["exposure"] = "1.2万"
    with pytest.raises(DataError, match="精确整数"):
        normalize_dataset(raw)


def test_previous_period_comparison_numbers() -> None:
    cur = load_input(EXAMPLES / "demo_input.json")
    prev = load_input(EXAMPLES / "demo_prev_input.json")
    comp = compare_periods(compute_platform_stats(cur), prev)
    prev_stats = {r["platform_code"]: r for r in compute_platform_stats(prev)}
    for row in comp:
        p = row["platform_code"]
        assert row["prev_count"] == prev_stats[p]["count"]
        assert row["prev_exposure"] == prev_stats[p]["exposure"]
        if prev_stats[p]["exposure"] > 0:
            expected = (row["exposure"] - row["prev_exposure"]) / row["prev_exposure"]
            assert abs(row["exposure_wow"] - expected) < 1e-12
