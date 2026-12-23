"""Excel rendering (openpyxl + Pillow thumbnails) for social-weekly-report."""

from __future__ import annotations

import math
import tempfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

from .core import PLATFORMS, compare_periods


def estimate_lines(text: str, chars_per_line: float) -> int:
    if not text:
        return 1
    total = 0
    for para in str(text).split("\n"):
        width = sum(1.0 if ord(ch) > 127 else 0.55 for ch in para)
        total += max(1, math.ceil(width / max(1.0, chars_per_line)))
    return total


def _build_styles() -> dict[str, Any]:
    thin = Side(style="thin", color="CBD5E1")
    med = Side(style="medium", color="64748B")
    return {
        "fill_hdr": PatternFill("solid", fgColor="D9EDF7"),
        "fill_sec": PatternFill("solid", fgColor="1E3A5F"),
        "fill_sub": PatternFill("solid", fgColor="EEF4F8"),
        "fill_period": PatternFill("solid", fgColor="F0FDF4"),
        "fill_alt": PatternFill("solid", fgColor="F8FAFC"),
        "fill_warn": PatternFill("solid", fgColor="FFF7ED"),
        "font_hdr": Font(name="Microsoft YaHei", size=9.5, bold=True, color="0F172A"),
        "font_sec": Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF"),
        "font_body": Font(name="Microsoft YaHei", size=9, color="1E293B"),
        "font_small": Font(name="Microsoft YaHei", size=8.5, color="334155"),
        "font_muted": Font(name="Microsoft YaHei", size=8.5, color="64748B"),
        "font_link": Font(name="Microsoft YaHei", size=8.5, color="1D4ED8", underline="single"),
        "font_warn": Font(name="Microsoft YaHei", size=9, color="9A3412"),
        "align_c": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "align_l": Alignment(horizontal="left", vertical="center", wrap_text=True),
        "align_tl": Alignment(horizontal="left", vertical="top", wrap_text=True),
        "border_cell": Border(left=thin, right=thin, top=thin, bottom=thin),
        "border_hdr": Border(left=thin, right=thin, top=thin, bottom=med),
    }


def _setup_print(ws, fit_w: int = 1, fit_h: int = 0, repeat_rows: str | None = "1:1") -> None:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = fit_h
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35
    ws.page_margins.header = 0.15
    ws.page_margins.footer = 0.15
    if repeat_rows:
        ws.print_title_rows = repeat_rows


def _make_thumb(src_path: str, dst_path: Path, box_w: int = 150, box_h: int = 150) -> Path:
    im = PILImage.open(src_path).convert("RGB")
    im.thumbnail((box_w - 6, box_h - 6), PILImage.Resampling.LANCZOS)
    canvas = PILImage.new("RGB", (box_w, box_h), (255, 255, 255))
    canvas.paste(im, ((box_w - im.width) // 2, (box_h - im.height) // 2))
    canvas.save(dst_path, "JPEG", quality=85)
    return dst_path


def _attach_image(ws, img_path: Path, col_0: int, row_0: int, pad_emu: int = 28575) -> None:
    xl_img = XLImage(str(img_path))
    xl_img.anchor = TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=col_0, colOff=pad_emu, row=row_0, rowOff=pad_emu),
        to=AnchorMarker(col=col_0 + 1, colOff=-pad_emu, row=row_0 + 1, rowOff=-pad_emu),
    )
    ws.add_image(xl_img)


def _header_row(ws, headers: list[str], widths: list[int | float], st: dict[str, Any]) -> dict[str, int]:
    ws.row_dimensions[1].height = 30
    for c, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(1, c, h)
        cell.fill = st["fill_hdr"]
        cell.font = st["font_hdr"]
        cell.alignment = st["align_c"]
        cell.border = st["border_hdr"]
        ws.column_dimensions[get_column_letter(c)].width = w
    return {h: i + 1 for i, h in enumerate(headers)}


def build_excel(
    out_path: str | Path,
    dataset: dict[str, Any],
    records: list[dict[str, Any]],
    audit_summary: dict[str, Any],
    stats_rows: list[dict[str, Any]],
    prev_dataset: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build the 4-sheet workbook (one atomic save) and return cover statistics."""
    out_p = Path(out_path).expanduser()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    st = _build_styles()
    wb = openpyxl.Workbook()

    # ---------------- Sheet 1: 内容明细 ----------------
    ws_pub = wb.active
    ws_pub.title = "内容明细"
    pub_headers = ["发布时间", "运营人", "发布账号", "发布平台", "链接", "封面", "标题", "正文",
                   "曝光", "点赞", "评论", "收藏", "转发"]
    pub_widths = [11.5, 10, 16, 9.5, 28, 7, 28, 50, 10, 8, 8, 12, 8]
    _header_row(ws_pub, pub_headers, pub_widths, st)

    cur_row = 2
    for rec in records:
        plat_order = ["shipinhao", "xiaohongshu", "douyin"]
        rows_in_group = [(p, rec["items"][p]) for p in plat_order if rec["items"].get(p) is not None]
        n_rows = len(rows_in_group)
        start_row = cur_row
        end_row = cur_row + n_rows - 1

        needed_h = min(240.0, max(estimate_lines(rec["content"], 30) * 12.2 + 8,
                                  estimate_lines(rec["title"], 14) * 13.5 + 8, n_rows * 26))
        per_row_h = max(24, round(needed_h / n_rows, 1))

        if rec["unmapped"]:
            row_fill = st["fill_warn"]
        elif rec["in_period"]:
            row_fill = st["fill_period"]
        else:
            row_fill = st["fill_alt"] if rec["g_idx"] % 2 == 0 else None

        for offset, (p, w) in enumerate(rows_in_group):
            r = start_row + offset
            ws_pub.row_dimensions[r].height = per_row_h
            link_val = w["link"] or "未提供链接"
            fav = "页面未显示" if w["favorites"] is None else w["favorites"]
            vals = [
                rec["date"] if offset == 0 else None,
                dataset["operator"] if offset == 0 else None,
                dataset["accounts"][p]["name"],
                w["platform_name"],
                link_val, "", rec["title"] if offset == 0 else None,
                rec["content"] if offset == 0 else None,
                w["exposure"], w["likes"], w["comments"], fav, w["shares"],
            ]
            for c, v in enumerate(vals, start=1):
                cell = ws_pub.cell(r, c, v)
                cell.border = st["border_cell"]
                if row_fill is not None:
                    cell.fill = row_fill
                if c == 5 and isinstance(v, str) and v.startswith("http"):
                    cell.hyperlink = v
                    cell.font = st["font_link"]
                    cell.alignment = st["align_l"]
                elif c == 7:
                    cell.font = st["font_body"]
                    cell.alignment = st["align_l"]
                elif c == 8:
                    cell.font = st["font_small"]
                    cell.alignment = st["align_tl"]
                elif c in (9, 10, 11, 13):
                    cell.font = st["font_body"]
                    cell.alignment = st["align_c"]
                    cell.number_format = "#,##0"
                elif c == 12:
                    cell.font = st["font_muted"] if isinstance(v, str) else st["font_body"]
                    cell.alignment = st["align_c"]
                    if isinstance(v, int):
                        cell.number_format = "#,##0"
                else:
                    cell.font = st["font_body"]
                    cell.alignment = st["align_c"]

        if n_rows > 1:
            for col_letter in ("A", "B", "G", "H"):
                ws_pub.merge_cells(f"{col_letter}{start_row}:{col_letter}{end_row}")
        cur_row = end_row + 1

    ws_pub.freeze_panes = "A2"
    _setup_print(ws_pub)

    # ---------------- Sheet 2: 周期汇总 ----------------
    ws_sum = wb.create_sheet("周期汇总")
    sum_headers = ["周期", "类型", "昵称", "链接", "平台", "发布数", "爆款数", "爆款率",
                   "曝光", "点赞", "评论", "已知收藏合计", "转发", "净涨粉", "运营人"]
    sum_widths = [24, 11, 16, 26, 9.5, 8.5, 8.5, 9, 11, 9, 9, 13, 9, 10, 10]
    if prev_dataset is not None:
        sum_headers += ["上期发布数", "上期曝光", "曝光环比", "发布环比"]
        sum_widths += [11, 11, 10, 10]
    hcol = _header_row(ws_sum, sum_headers, sum_widths, st)
    pct_headers = {"爆款率", "曝光环比", "发布环比"}
    int_headers = {"发布数", "爆款数", "曝光", "点赞", "评论", "已知收藏合计", "转发", "净涨粉",
                   "上期发布数", "上期曝光"}

    comp_rows = compare_periods(stats_rows, prev_dataset) if prev_dataset is not None else stats_rows
    for idx, rdata in enumerate(comp_rows, start=2):
        ws_sum.row_dimensions[idx].height = 26
        row_map = {
            "周期": rdata["period_label"], "类型": "运营账号", "昵称": rdata["nickname"],
            "链接": rdata["url"] or "未提供链接", "平台": rdata["platform"],
            "发布数": rdata["count"], "爆款数": rdata["viral_count"], "爆款率": rdata["viral_rate"],
            "曝光": rdata["exposure"], "点赞": rdata["likes"], "评论": rdata["comments"],
            "已知收藏合计": rdata["favorites_known_sum"], "转发": rdata["shares"],
            "净涨粉": rdata["net_follows"] if rdata["net_follows"] is not None else "未提供",
            "运营人": rdata["operator"] or "未填写",
        }
        if prev_dataset is not None:
            row_map.update({
                "上期发布数": rdata["prev_count"], "上期曝光": rdata["prev_exposure"],
                "曝光环比": rdata["exposure_wow"] if rdata["exposure_wow"] is not None else "上期无基数",
                "发布环比": rdata["count_wow"] if rdata["count_wow"] is not None else "上期无基数",
            })
        for name, v in row_map.items():
            c = hcol[name]
            cell = ws_sum.cell(idx, c, v)
            cell.border = st["border_cell"]
            cell.font = st["font_body"]
            cell.alignment = st["align_c"]
            if name == "链接" and isinstance(v, str) and v.startswith("http"):
                cell.hyperlink = v
                cell.font = st["font_link"]
                cell.alignment = st["align_l"]
            if name in pct_headers and isinstance(v, (int, float)):
                cell.number_format = "0.00%"
            elif name in int_headers and isinstance(v, (int, float)):
                cell.number_format = "#,##0"
            elif isinstance(v, str) and name in ("净涨粉", "曝光环比", "发布环比"):
                cell.font = st["font_muted"]

    tr = len(comp_rows) + 2
    ws_sum.cell(tr, 1, "三平台合计 / 整体")
    ws_sum.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=5)
    for cc in range(1, 6):
        ws_sum.cell(tr, cc).border = st["border_cell"]
        ws_sum.cell(tr, cc).fill = st["fill_sub"]
        ws_sum.cell(tr, cc).font = st["font_hdr"]

    total_count = sum(r["count"] for r in stats_rows)
    total_viral = sum(r["viral_count"] for r in stats_rows)
    total_exp = sum(r["exposure"] for r in stats_rows)
    summary_by_name: dict[str, Any] = {
        "发布数": total_count, "爆款数": total_viral,
        "爆款率": (total_viral / total_count if total_count else 0.0),
        "曝光": total_exp, "点赞": sum(r["likes"] for r in stats_rows),
        "评论": sum(r["comments"] for r in stats_rows),
        "已知收藏合计": sum(r["favorites_known_sum"] for r in stats_rows),
        "转发": sum(r["shares"] for r in stats_rows),
        "净涨粉": sum(r["net_follows"] for r in stats_rows if r["net_follows"] is not None),
    }
    if prev_dataset is not None:
        prev_exp_sum = sum(r["prev_exposure"] for r in comp_rows)
        prev_cnt_sum = sum(r["prev_count"] for r in comp_rows)
        summary_by_name.update({
            "上期发布数": prev_cnt_sum, "上期曝光": prev_exp_sum,
            "曝光环比": ((total_exp - prev_exp_sum) / prev_exp_sum) if prev_exp_sum else "上期无基数",
            "发布环比": ((total_count - prev_cnt_sum) / prev_cnt_sum) if prev_cnt_sum else "上期无基数",
        })
    for name, val in summary_by_name.items():
        c = hcol[name]
        cell = ws_sum.cell(tr, c, val)
        cell.font = st["font_hdr"]
        cell.alignment = st["align_c"]
        cell.border = st["border_cell"]
        cell.fill = st["fill_sub"]
        if name in pct_headers and isinstance(val, (int, float)):
            cell.number_format = "0.00%"
        elif name in int_headers and isinstance(val, (int, float)):
            cell.number_format = "#,##0"

    notes = [
        f"【统计口径】周期：{dataset['period']['label']}（按 publish_time 日期落在 {dataset['period']['start']}~{dataset['period']['end']} 筛选，与分组先后顺序无关）；爆款定义为曝光 > {dataset['viral_threshold']:,}。",
        f"【分组核对】groups.json 显式映射 {audit_summary['configured_group_count']} 组；输入共 {audit_summary['total_input_works']} 条作品，其中未分组 {audit_summary['unmapped_count']} 条已在「内容明细」末尾保留并以浅橙底色标出（绝不静默丢弃）。",
        "【数值与字段】本页写入计算后的静态数值（非 Excel 公式），方便 pandas / openpyxl / 在线预览器直接读取。「净涨粉」来自 input.json 的 net_follows；未提供的收藏字段以「页面未显示」展示、不计入已知收藏合计。",
    ]
    for i, txt in enumerate(notes, start=1):
        r = tr + 1 + i
        ws_sum.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ws_sum.max_column)
        cell = ws_sum.cell(r, 1, txt)
        cell.font = st["font_warn"] if (i == 2 and audit_summary["unmapped_count"]) else st["font_body"]
        cell.alignment = st["align_l"]
        ws_sum.row_dimensions[r].height = 28
    ws_sum.freeze_panes = "A2"
    _setup_print(ws_sum, fit_h=1)

    # ---------------- Sheet 3: 封面 ----------------
    ws_cov = wb.create_sheet("封面")
    cov_headers = ["组号", "发布日期", "主题标题", "视频号封面", "小红书封面", "抖音封面"]
    _header_row(ws_cov, cov_headers, [9, 12, 36, 20, 20, 20], st)
    ws_cov.row_dimensions[1].height = 26

    embedded = {p: 0 for p in PLATFORMS}
    missing = {p: 0 for p in PLATFORMS}
    present_total = {p: 0 for p in PLATFORMS}

    # TemporaryDirectory MUST wrap wb.save(), because openpyxl reads XLImage files at save time.
    with tempfile.TemporaryDirectory(prefix="srr_thumbs_") as tmp:
        tmp_dir = Path(tmp)
        for rec in records:
            r = rec["g_idx"] + 1
            ws_cov.row_dimensions[r].height = 96
            r_fill = (st["fill_warn"] if rec["unmapped"] else
                      st["fill_period"] if rec["in_period"] else
                      (st["fill_alt"] if rec["g_idx"] % 2 == 0 else None))
            for c, v in enumerate([rec["g_idx"], rec["date"], rec["title"]], start=1):
                cell = ws_cov.cell(r, c, v)
                cell.font = st["font_body"]
                cell.alignment = st["align_c"] if c <= 2 else st["align_l"]
                cell.border = st["border_cell"]
                if r_fill is not None:
                    cell.fill = r_fill
            for offset, p in enumerate(PLATFORMS, start=4):
                cell = ws_cov.cell(r, offset, "")
                cell.border = st["border_cell"]
                cell.alignment = st["align_c"]
                if r_fill is not None:
                    cell.fill = r_fill
                w = rec["items"].get(p)
                if w is None:
                    cell.value = "未发布 / 未收录"
                    cell.font = st["font_muted"]
                    continue
                present_total[p] += 1
                src = w.get("cover_abs")
                if src and Path(src).is_file():
                    thumb = _make_thumb(src, tmp_dir / f"{rec['g_idx']}_{p}.jpg")
                    _attach_image(ws_cov, thumb, offset - 1, r - 1)
                    embedded[p] += 1
                else:
                    cell.value = "未提供封面"
                    cell.font = st["font_warn"]
                    missing[p] += 1

        # ---------------- Sheet 4: 说明 ----------------
        ws_note = wb.create_sheet("说明")
        for c, w in enumerate([20, 22, 22, 52, 28], start=1):
            ws_note.column_dimensions[get_column_letter(c)].width = w
        nr = 1

        def add_section(title_text: str) -> None:
            nonlocal nr
            ws_note.merge_cells(f"A{nr}:E{nr}")
            cell = ws_note.cell(nr, 1, title_text)
            cell.fill = st["fill_sec"]
            cell.font = st["font_sec"]
            cell.alignment = st["align_l"]
            ws_note.row_dimensions[nr].height = 24
            nr += 1

        def add_kv(k: str, v: str, warn: bool = False) -> None:
            nonlocal nr
            ws_note.cell(nr, 1, k).font = st["font_hdr"]
            ws_note.cell(nr, 1).fill = st["fill_sub"]
            ws_note.cell(nr, 1).alignment = st["align_c"]
            ws_note.cell(nr, 1).border = st["border_cell"]
            ws_note.merge_cells(f"B{nr}:E{nr}")
            vc = ws_note.cell(nr, 2, v)
            vc.font = st["font_warn"] if warn else st["font_body"]
            vc.alignment = st["align_l"]
            if warn:
                vc.fill = st["fill_warn"]
            for cc in range(2, 6):
                ws_note.cell(nr, cc).border = st["border_cell"]
            ws_note.row_dimensions[nr].height = max(22, estimate_lines(v, 68) * 15 + 6)
            nr += 1

        add_section("一、统计概况与分组覆盖核对")
        add_kv("报告标题 / 运营人", f"{dataset['title']}　|　运营人：{dataset['operator'] or '未填写'}")
        add_kv("统计周期", f"{dataset['period']['label']}（{dataset['period']['start']} 至 {dataset['period']['end']}）")
        add_kv("作品与分组规模", f"输入公开作品共 {audit_summary['total_input_works']} 条（视频号 {audit_summary['input_counts']['shipinhao']}、小红书 {audit_summary['input_counts']['xiaohongshu']}、抖音 {audit_summary['input_counts']['douyin']}）；配置分组 {audit_summary['configured_group_count']} 个，输出分组 {audit_summary['group_count']} 个（含自动保留的未分组项）。")
        add_kv("分组校验结论", f"重复分配 0 次（脚本强制拦截）、未知 ID 0 个（脚本强制拦截）、未分组作品 {audit_summary['unmapped_count']} 条。分组关系来自外部 groups.json 显式映射，并非 AI 自动语义聚类；本工具的价值是强制核对完整性与可复现排版。")
        add_kv("封面嵌入情况", f"共嵌入 {sum(embedded.values())} 张缩略图（视频号 {embedded['shipinhao']}/{present_total['shipinhao']}、小红书 {embedded['xiaohongshu']}/{present_total['xiaohongshu']}、抖音 {embedded['douyin']}/{present_total['douyin']}）；缺封面单元格数 {sum(missing.values())}。临时缩略图已在保存后自动清理。")
        if audit_summary["unmapped_works"]:
            add_kv("未分组作品 ID 清单", "以下作品未写入 groups.json，已自动追加到「内容明细」末尾：" + "、".join(audit_summary["unmapped_works"]), warn=True)

        nr += 1
        add_section("二、指标口径说明")
        add_kv("曝光与互动", "曝光、点赞、评论、转发取输入 JSON 中的精确整数；不接受「1.2万」等约数。收藏字段若为 null / 空 / 「页面未显示」，明细页显示「页面未显示」，周期汇总只累加已知值。")
        add_kv("爆款定义", f"单条作品曝光严格大于 {dataset['viral_threshold']:,}（可在 input.json 的 viral_threshold 字段修改）。")
        add_kv("净涨粉口径", "来自 input.json 的 net_follows（各平台数据中心的周期净增关注）；未填写时显示「未提供」，不用期末减期初粉丝数强行倒推。")

        excluded = dataset.get("excluded", [])
        nr += 1
        add_section(f"三、未纳入统计的排除作品清单（共 {len(excluded)} 条，来自 input.json）")
        for c, h in enumerate(["平台", "发布时间", "排除状态", "作品标题", "具体原因/备注"], start=1):
            cell = ws_note.cell(nr, c, h)
            cell.fill = st["fill_sub"]
            cell.font = st["font_hdr"]
            cell.alignment = st["align_c"]
            cell.border = st["border_cell"]
        ws_note.row_dimensions[nr].height = 24
        nr += 1
        for item in excluded:
            vals = [str(item.get("platform", "")), str(item.get("publish_time", "")),
                    str(item.get("status", "")), str(item.get("title", "")), str(item.get("reason", ""))]
            for c, v in enumerate(vals, start=1):
                cell = ws_note.cell(nr, c, v)
                cell.font = st["font_small"]
                cell.alignment = st["align_c"] if c <= 3 else st["align_l"]
                cell.border = st["border_cell"]
            ws_note.row_dimensions[nr].height = 24
            nr += 1

        _setup_print(ws_note, repeat_rows=None)
        wb.save(out_p)

    return {
        "out_path": str(out_p.resolve()),
        "embedded_covers": embedded,
        "missing_covers": missing,
        "present_covers": present_total,
        "sheets": wb.sheetnames,
    }
