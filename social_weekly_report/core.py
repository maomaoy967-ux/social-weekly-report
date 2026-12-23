"""Data validation, explicit-ID cross-platform grouping and metric aggregation.

Design notes:
- Grouping is an explicit mapping supplied in groups.json (NOT automatic AI clustering).
  This module audits that mapping: duplicate assignment, unknown IDs, unknown platform
  codes and unmapped works are all surfaced deterministically.
- Every input work row is guaranteed to appear in the report, even if groups.json forgot it.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

PLATFORMS = ("shipinhao", "xiaohongshu", "douyin")
PLATFORM_NAMES = {"shipinhao": "视频号", "xiaohongshu": "小红书", "douyin": "抖音"}
PLATFORM_ORDER = PLATFORMS

_ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")


class DataError(ValueError):
    """Invalid input data format or value."""


class GroupingError(ValueError):
    """Invalid cross-platform mapping (duplicate, missing ID, unmapped in strict mode...)."""


def clean_excel_text(s: Any) -> str:
    if s is None:
        return ""
    return _ILLEGAL_XLSX_CHARS.sub("", str(s))


def parse_metric(value: Any, field: str, work_label: str, allow_na: bool = False) -> int | None:
    if value is None or (isinstance(value, str) and value.strip() in ("", "页面未显示", "未显示")):
        if allow_na:
            return None
        raise DataError(f"作品 {work_label} 的 {field} 不能为空（收到 {value!r}）")
    if isinstance(value, bool):
        raise DataError(f"作品 {work_label} 的 {field} 不能是布尔值")
    if isinstance(value, int):
        if value < 0:
            raise DataError(f"作品 {work_label} 的 {field} 不能为负数：{value}")
        return value
    if isinstance(value, float) and value.is_integer():
        return parse_metric(int(value), field, work_label, allow_na)
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    raise DataError(
        f"作品 {work_label} 的 {field} 需要精确整数（收到 {value!r}）；"
        "本工具不接受「1.2万」「约500」等约数，以免把估算值当成精确数据。"
    )


def _normalize_work(raw: dict[str, Any], plat: str, idx: int) -> dict[str, Any]:
    if not isinstance(raw, dict):
        raise DataError(f"平台 {plat} 的第 {idx} 条作品不是 JSON 对象")
    wid = raw.get("id") or raw.get("link")
    if not wid or not str(wid).strip():
        raise DataError(f"平台 {plat} 的第 {idx} 条作品缺少唯一 id（未提供 id 时也可用 link 作为唯一键）")
    wid = str(wid).strip()
    publish_time = str(raw.get("publish_time") or "").strip()
    if len(publish_time) < 10:
        raise DataError(f"作品 {plat}:{wid} 缺少 publish_time（格式如 2026-12-07 12:30）")
    label = f"{plat}:{wid}"
    fav_raw = raw.get("favorites")
    fav_val = None if fav_raw is None or str(fav_raw).strip() in ("", "页面未显示", "未显示") else parse_metric(fav_raw, "favorites", label)
    return {
        "id": wid,
        "platform": plat,
        "platform_name": PLATFORM_NAMES[plat],
        "publish_time": publish_time,
        "date": publish_time[:10],
        "title": clean_excel_text(raw.get("title", "")).strip(),
        "content": clean_excel_text(raw.get("content", "")).strip(),
        "link": clean_excel_text(raw.get("link", "")).strip(),
        "cover": raw.get("cover") if isinstance(raw.get("cover"), str) else None,
        "exposure": parse_metric(raw.get("exposure", 0), "exposure", label),
        "likes": parse_metric(raw.get("likes", 0), "likes", label),
        "comments": parse_metric(raw.get("comments", 0), "comments", label),
        "favorites": fav_val,
        "shares": parse_metric(raw.get("shares", 0), "shares", label),
    }


def normalize_dataset(raw: dict[str, Any], source_dir: Path | None = None) -> dict[str, Any]:
    if not isinstance(raw, dict):
        raise DataError("输入 JSON 顶层必须是对象")
    period = raw.get("period") or {}
    start = str(period.get("start") or "").strip()
    end = str(period.get("end") or "").strip()
    if not start or not end:
        raise DataError("period 必须包含 start 与 end（YYYY-MM-DD）")

    accounts_raw = raw.get("accounts") or {}
    for code in accounts_raw:
        if code not in PLATFORMS:
            raise DataError(f"accounts 中出现未知平台代码 {code!r}，支持：{', '.join(PLATFORMS)}")

    works_raw = raw.get("works") or {}
    if not isinstance(works_raw, dict):
        raise DataError("works 必须是以平台代码为键的对象")
    for code in works_raw:
        if code not in PLATFORMS:
            raise DataError(f"works 中出现未知平台代码 {code!r}，支持：{', '.join(PLATFORMS)}")

    works: dict[str, list[dict[str, Any]]] = {p: [] for p in PLATFORMS}
    seen: dict[str, set[str]] = {p: set() for p in PLATFORMS}
    for p in PLATFORMS:
        for i, item in enumerate(works_raw.get(p, [])):
            w = _normalize_work(item, p, i)
            if w["id"] in seen[p]:
                raise DataError(f"平台 {p} 中存在重复的作品 id：{w['id']}")
            seen[p].add(w["id"])
            if w["cover"] and source_dir is not None and not Path(w["cover"]).is_absolute():
                w["cover_abs"] = str((source_dir / w["cover"]).resolve())
            else:
                w["cover_abs"] = w["cover"]
            works[p].append(w)

    nf_raw = raw.get("net_follows") or {}
    net_follows: dict[str, int | None] = {}
    for p in PLATFORMS:
        v = nf_raw.get(p)
        net_follows[p] = None if v is None or v == "" else parse_metric(v, f"net_follows.{p}", p)

    accounts = {}
    for p in PLATFORMS:
        a = accounts_raw.get(p) or {}
        accounts[p] = {"name": str(a.get("name") or f"{PLATFORM_NAMES[p]}账号"), "url": str(a.get("url") or "")}

    excluded = raw.get("excluded") or []
    if not isinstance(excluded, list):
        raise DataError("excluded 必须是数组（可省略）")

    return {
        "title": str(raw.get("title") or "三平台运营数据周报"),
        "operator": clean_excel_text(raw.get("operator", "")).strip(),
        "period": {"label": str(period.get("label") or f"{start} 至 {end}"), "start": start, "end": end},
        "viral_threshold": int(raw.get("viral_threshold", 10000)),
        "accounts": accounts,
        "net_follows": net_follows,
        "works": works,
        "excluded": excluded,
        "source_dir": str(source_dir) if source_dir is not None else "",
    }


def load_input(path: str | Path) -> dict[str, Any]:
    p = Path(path).expanduser()
    raw = json.loads(p.read_text(encoding="utf-8-sig"))
    return normalize_dataset(raw, p.resolve().parent)


def load_groups(path: str | Path) -> list[dict[str, Any]]:
    p = Path(path).expanduser()
    raw = json.loads(p.read_text(encoding="utf-8-sig"))
    groups = raw.get("groups") if isinstance(raw, dict) else raw
    if not isinstance(groups, list):
        raise GroupingError("groups.json 必须是包含 groups 数组的对象（或直接为分组数组）")
    out = []
    for i, g in enumerate(groups, start=1):
        if not isinstance(g, dict) or not isinstance(g.get("items"), dict):
            raise GroupingError(f"第 {i} 个分组格式错误，应为含 items 对象的分组")
        gid = str(g.get("id") or f"G{i:02d}")
        items = g["items"]
        for code in items:
            if code not in PLATFORMS:
                raise GroupingError(f"分组 {gid} 中出现未知平台代码 {code!r}")
        out.append({
            "id": gid,
            "label": str(g.get("label") or g.get("note") or ""),
            "items": {p: (str(v) if v is not None else None) for p, v in items.items()},
        })
    return out


def _pick_title(works_map: dict[str, dict[str, Any] | None]) -> str:
    for p in ("xiaohongshu", "douyin", "shipinhao"):
        w = works_map.get(p)
        if w and w["title"] and len(w["title"]) <= 60:
            return w["title"]
    for p in ("douyin", "xiaohongshu", "shipinhao"):
        w = works_map.get(p)
        if w and w["title"]:
            return w["title"]
    return ""


def _pick_content(works_map: dict[str, dict[str, Any] | None]) -> str:
    cands = [w["content"] for p in ("xiaohongshu", "shipinhao", "douyin")
             if (w := works_map.get(p)) is not None and w["content"]]
    return max(cands, key=lambda x: min(len(x), 800)) if cands else ""


def build_groups(dataset: dict[str, Any], groups_cfg: list[dict[str, Any]],
                 strict: bool = False) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Build ordered groups from explicit mapping and audit completeness.

    Returns (group_records, audit_summary).
    Raises GroupingError on duplicate item assignment, unknown item IDs, or
    unmapped works when strict=True. Otherwise unmapped works are appended as
    singleton groups flagged unmapped=True so no row is ever silently dropped.
    """
    works = dataset["works"]
    by_id = {p: {w["id"]: w for w in works[p]} for p in PLATFORMS}
    used: dict[str, dict[str, str]] = {p: {} for p in PLATFORMS}
    start, end = dataset["period"]["start"], dataset["period"]["end"]
    records: list[dict[str, Any]] = []

    for g_idx, g in enumerate(groups_cfg, start=1):
        for code in g["items"]:
            if code not in PLATFORMS:
                raise GroupingError(f"分组 {g['id']} 中出现未知平台代码 {code!r}")
        items_map: dict[str, dict[str, Any] | None] = {p: None for p in PLATFORMS}
        for p in PLATFORMS:
            wid = g["items"].get(p)
            if wid is None:
                continue
            if wid not in by_id[p]:
                raise GroupingError(f"分组 {g['id']} 引用了 {PLATFORM_NAMES[p]}不存在的作品 ID：{wid!r}")
            if wid in used[p]:
                raise GroupingError(
                    f"作品 {PLATFORM_NAMES[p]}:{wid} 被重复分配到多个分组：{used[p][wid]} 和 {g['id']}"
                )
            used[p][wid] = g["id"]
            items_map[p] = by_id[p][wid]

        present = [w for w in items_map.values() if w is not None]
        if not present:
            raise GroupingError(f"分组 {g['id']} 没有任何平台的作品（空分组）")
        date = min(w["date"] for w in present)
        in_period = (start <= date <= end)
        for w in present:
            if start <= w["date"] <= end:
                in_period = True

        records.append({
            "g_idx": g_idx,
            "group_id": g["id"],
            "label": g.get("label", ""),
            "date": date,
            "title": _pick_title(items_map),
            "content": _pick_content(items_map),
            "items": items_map,
            "in_period": in_period,
            "unmapped": False,
        })

    unmapped_ids: list[str] = []
    for p in PLATFORMS:
        for w in works[p]:
            if w["id"] not in used[p]:
                unmapped_ids.append(f"{p}:{w['id']}")

    if unmapped_ids and strict:
        raise GroupingError(
            f"有 {len(unmapped_ids)} 条作品未在 groups.json 中分组（strict 模式拒绝继续）："
            + ", ".join(unmapped_ids[:20]) + (" ..." if len(unmapped_ids) > 20 else "")
        )

    for w_id in unmapped_ids:
        p, wid = w_id.split(":", 1)
        items_map = {k: None for k in PLATFORMS}
        items_map[p] = by_id[p][wid]
        w = by_id[p][wid]
        g_idx = len(records) + 1
        records.append({
            "g_idx": g_idx,
            "group_id": f"UNMAPPED-{g_idx:03d}",
            "label": "未在 groups.json 中映射（自动保留）",
            "date": w["date"],
            "title": w["title"] or wid,
            "content": w["content"],
            "items": items_map,
            "in_period": (start <= w["date"] <= end),
            "unmapped": True,
        })

    input_counts = {p: len(works[p]) for p in PLATFORMS}
    summary = {
        "input_counts": input_counts,
        "total_input_works": sum(input_counts.values()),
        "group_count": len(records),
        "configured_group_count": len(groups_cfg),
        "unmapped_count": len(unmapped_ids),
        "unmapped_works": unmapped_ids,
        "duplicate_assignments": 0,
        "complete_coverage": (len(unmapped_ids) == 0),
        "excluded_count": len(dataset.get("excluded", [])),
    }
    return records, summary


def compute_platform_stats(dataset: dict[str, Any]) -> list[dict[str, Any]]:
    """Compute period metrics per platform from publish_time date range (order-independent)."""
    start = dataset["period"]["start"]
    end = dataset["period"]["end"]
    thr = dataset["viral_threshold"]
    rows = []
    for p in PLATFORMS:
        in_p = [w for w in dataset["works"][p] if start <= w["date"] <= end]
        n = len(in_p)
        viral = sum(1 for w in in_p if w["exposure"] > thr)
        exposure = sum(w["exposure"] for w in in_p)
        favs_known = [w["favorites"] for w in in_p if w["favorites"] is not None]
        rows.append({
            "platform_code": p,
            "platform": PLATFORM_NAMES[p],
            "nickname": dataset["accounts"][p]["name"],
            "url": dataset["accounts"][p]["url"],
            "period_label": dataset["period"]["label"],
            "count": n,
            "viral_count": viral,
            "viral_rate": (viral / n) if n else 0.0,
            "exposure": exposure,
            "likes": sum(w["likes"] for w in in_p),
            "comments": sum(w["comments"] for w in in_p),
            "favorites_known_sum": sum(favs_known) if favs_known else 0,
            "favorites_missing": n - len(favs_known),
            "shares": sum(w["shares"] for w in in_p),
            "net_follows": dataset["net_follows"][p],
            "operator": dataset["operator"],
        })
    return rows


def compare_periods(cur_rows: list[dict[str, Any]], prev_dataset: dict[str, Any]) -> list[dict[str, Any]]:
    prev = {r["platform_code"]: r for r in compute_platform_stats(prev_dataset)}
    out = []
    for r in cur_rows:
        pr = prev[r["platform_code"]]
        exp_delta = ((r["exposure"] - pr["exposure"]) / pr["exposure"]) if pr["exposure"] > 0 else None
        cnt_delta = ((r["count"] - pr["count"]) / pr["count"]) if pr["count"] > 0 else None
        merged = dict(r)
        merged.update({
            "prev_count": pr["count"],
            "prev_exposure": pr["exposure"],
            "exposure_wow": exp_delta,
            "count_wow": cnt_delta,
        })
        out.append(merged)
    return out
