"""Deterministically regenerate the synthetic example JSON files in this folder."""
from __future__ import annotations

import datetime as dt
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent

TOPICS = [
    ("手机端网页 0 外网请求也能跑？离线单页拆解", "用纯前端打包把交互说明做成离线 HTML，断网也能演示。"),
    ("面试讲项目别再只说「我参与了」", "把输入、规则、边界条件和回执四件事讲清楚，比堆名词更管用。"),
    ("封面 3 秒定生死：三个改稿前后对比", "同一条内容换三种信息层级封面，点击欲差距从哪来。"),
    ("把 200 条作品核对一遍，我发现了 3 个口径坑", "播放、曝光、观看不是一回事，跨平台拼总数前先看口径。"),
    ("用 Python 把周报重复排版自动化", "人工对 Excel 格式的时间省下来做选题复盘。"),
    ("为什么 AI 生成的封面总有股模板味？", "统一边框、字号层级和留白，比多加装饰更高级。"),
    ("用户评论里藏着下一周的选题库", "把高频追问整理成选题卡，更新不再靠灵感。"),
    ("短视频开头第 2 秒的静音检查", "导出前先做音画同步校验，避免白字幕空等半秒。"),
    ("小号测试选题，大号沉淀人设", "不同账号承担不同实验任务，看数据先看目标。"),
    ("给内容建一张「可追溯来源表」", "每个数字标清出处和截取时间，汇报时不慌。"),
    ("复盘不是找借口：区分运气和可复用动作", "爆款要拆结构，不只看播放量总数。"),
    ("年底整理作品集：先删掉这 4 类半成品", "宁可放 5 个闭环作品，也不要 20 个打不开的文件夹。"),
]

PLAT_META = [
    ("shipinhao", "视频号", "wc"),
    ("xiaohongshu", "小红书", "xhs"),
    ("douyin", "抖音", "dy"),
]


def build_period(start: str, end: str, span_days: int, counts: dict[str, int],
                 seed_offset: int, net_follows: dict[str, int], excluded_date: str) -> dict:
    start_d = dt.date.fromisoformat(start)
    works = {p[0]: [] for p in PLAT_META}
    for code, pname, prefix in PLAT_META:
        for i in range(counts.get(code, 0)):
            title, desc = TOPICS[(i + seed_offset) % len(TOPICS)]
            day_str = (start_d + dt.timedelta(days=i % span_days)).isoformat()
            exp = 850 + (i * 1370 + seed_offset * 310) % 18000
            if i == 0 and start == "2026-12-07":
                exp = 12500  # one guaranteed viral item (>10000)
            works[code].append({
                "id": f"{prefix}-{i + 1:03d}",
                "publish_time": f"{day_str} 10:30",
                "title": f"{title}｜第 {i + 1} 期" if code == "douyin" else title,
                "content": f"{desc}\n本期聚焦：{title}（{pname}演示文案，数据纯属虚构）。",
                "link": f"https://example.com/{code}/post/{i + 1}" if code != "shipinhao" else "",
                "exposure": exp,
                "likes": 12 + (exp // 300),
                "comments": 2 + (i % 9),
                "favorites": None if code == "shipinhao" else (5 + i % 15),
                "shares": 3 + (i % 12),
                "cover": f"covers/{code}_{i + 1:03d}.jpg",
            })
    return {
        "title": "三平台运营数据周报（合成演示数据）",
        "operator": "示例运营",
        "period": {"label": f"{start} 至 {end}", "start": start, "end": end},
        "viral_threshold": 10000,
        "accounts": {
            "shipinhao": {"name": "示例视频号", "url": ""},
            "xiaohongshu": {"name": "示例小红书", "url": "https://example.com/profile/xhs"},
            "douyin": {"name": "示例抖音", "url": "https://example.com/profile/dy"},
        },
        "net_follows": net_follows,
        "works": works,
        "excluded": [
            {"platform": "小红书", "publish_time": f"{excluded_date} 09:00", "status": "仅自己可见",
             "title": "内部草稿预览（合成示例）", "reason": "私密测试稿，未公开，不纳入统计"}
        ],
    }


def main() -> None:
    # 31 works in current file: groups cover 30 of them (k=0..9), plus 1 XHS-only item (xhs-011)
    # left unmapped on purpose? Keep default demo 100% mapped: put xhs-011 in group T11!
    cur = build_period("2026-12-07", "2026-12-13", 10,
                       {"shipinhao": 10, "xiaohongshu": 11, "douyin": 10},
                       seed_offset=0, net_follows={"shipinhao": 5, "xiaohongshu": 12, "douyin": 4},
                       excluded_date="2026-12-08")
    prev = build_period("2026-11-30", "2026-12-06", 7,
                        {"shipinhao": 8, "xiaohongshu": 9, "douyin": 8},
                        seed_offset=3, net_follows={"shipinhao": 3, "xiaohongshu": 8, "douyin": 6},
                        excluded_date="2026-12-01")

    groups = []
    for k in range(10):
        groups.append({
            "id": f"T{k + 1:02d}",
            "label": f"跨平台选题 {k + 1:02d}",
            "items": {"shipinhao": f"wc-{k + 1:03d}", "xiaohongshu": f"xhs-{k + 1:03d}", "douyin": f"dy-{k + 1:03d}"},
        })
    groups.append({"id": "T11", "label": "小红书单平台加更", "items": {"xiaohongshu": "xhs-011"}})

    (HERE / "demo_input.json").write_text(json.dumps(cur, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (HERE / "demo_prev_input.json").write_text(json.dumps(prev, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (HERE / "groups.json").write_text(json.dumps({"groups": groups}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("Wrote demo_input.json, demo_prev_input.json, groups.json")


if __name__ == "__main__":
    main()
