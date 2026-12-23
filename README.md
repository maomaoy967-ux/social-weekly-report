# social-weekly-report · 可审计的三平台周报 Excel 生成器

把**视频号 / 小红书 / 抖音**三个平台的公开作品明细，按外部配置表里的跨平台选题映射整理成一份带封面的 Excel 周报，并自动核对你的分组映射有没有漏、有没有重复、有没有写错 ID。

> **先说清楚口径（不吹牛）**：跨平台选题分组来自 `groups.json` 里的**人工显式映射**，**不是 AI 自动聚类**。本工具解决的是最容易出错的下游环节：**映射合法性审计 + 未分组兜底 + 指标汇总计算 + 带封面缩略图的规范 Excel 排版**。仓库内数据全部为虚构演示数据。

## 为什么比“写死下标的脚本”好用

从实际运营周报脚本整理成开源版时，修掉了几个真容易翻车的点：

1. **不再用数组下标 `(0, 0, 0)` 对应作品，改用作品 `id` 匹配**：
   - 原做法一旦在原始列表里删掉一条私密作品或重新排序，后面几十个分组全部错位且不会报错。
   - 现在按 `id` 精确查找，错 ID、空分组、同一作品被塞进两个分组会直接报错退出（退出码 `2`）。
2. **绝不静默丢作品**：没有写进 `groups.json` 的作品不会被悄悄略过——会自动以单条分组追加到「内容明细」末尾，标橙色底纹、在「说明」页列出 ID；如需零容忍可加 `--strict`（有未分组作品直接拒绝生成）。
3. **“本周”按真实日期算，不看排在第几行**：周期发布数、曝光、爆款数按 `publish_time` 是否落在 `period.start ~ period.end` 内计算。**把 `groups.json` 的分组顺序打乱，周报数字一分不差**（修复了原脚本默认“前 7 组就是本周”的脆弱假设）。
4. **汇总页写静态数值而非公式**：保证面试官/同事用 `pandas.read_excel`、在线预览器或不计算公式的工具打开时也能直接看到数字，而不是 `NaN`。
5. **缺失字段不硬转 int**：视频号等后台不展示收藏的字段写 `null` 即可，明细里显示「页面未显示」且不崩溃；曝光等字段拒绝 `"1.2万"` 这类约数，强制精确整数。
6. **临时缩略图用完即焚**：Pillow 缩略图放在系统临时目录，在 `wb.save()` 完成后自动删除，不会在项目里留一堆 `covers_thumb/` 缓存文件。

## 生成的 4 张工作表

| 工作表 | 内容 |
|---|---|
| `内容明细` | 按选题分组排列三平台作品（视频号 → 小红书 → 抖音），合并组内日期/标题/正文，带可点击超链接；浅绿底为统计周期内作品，浅橙底为未分组兜底项 |
| `周期汇总` | 各平台发布数、爆款数（曝光 > 阈值）、爆款率、曝光/赞/评/藏/转合计、净涨粉、运营人、三平台合计；提供 `--prev-input` 时额外给出上期与环比 |
| `封面` | 按组并排嵌入三平台封面缩略图，缺图显示「未提供封面」 |
| `说明` | 输入条数、映射覆盖数、未分组清单、封面嵌入统计、口径说明、来自 `input.json` 的私密/未过审排除作品清单 |

## 安装

需要 Python 3.10+：

```bash
git clone https://github.com/maomaoy967-ux/social-weekly-report.git
cd social-weekly-report
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -e .[test]
```

## 30 秒跑通演示

仓库自带纯虚构的 `examples/demo_input.json`、`examples/demo_prev_input.json` 和 `examples/groups.json`（连封面临时图都不生成也能直接出表，只是封面页写「未提供封面」）。

想顺便看到封面缩略图效果，先跑一句封面生成脚本（用 Pillow 画彩色占位图，全 ASCII 标签不挑字体）：

```bash
# 1. （可选）生成虚构封面缩略图素材到 examples/covers/
python examples/make_demo_covers.py

# 2. 生成周报 Excel + 核对摘要 JSON
python build_report.py \
  --input examples/demo_input.json \
  --groups examples/groups.json \
  --prev-input examples/demo_prev_input.json \
  --out output/weekly_report.xlsx \
  --summary output/summary.json
```

也可以用安装好的命令行 `social-weekly-report ...` 或 `python -m social_weekly_report ...`，参数完全相同。生成的文件都在 `.gitignore` 忽略的目录里。

## 数据格式

### `input.json`

```jsonc
{
  "title": "三平台运营数据周报",
  "operator": "张三",
  "period": { "label": "2026-12-07 至 2026-12-13", "start": "2026-12-07", "end": "2026-12-13" },
  "viral_threshold": 10000,
  "accounts": {
    "shipinhao": { "name": "我的视频号", "url": "" },
    "xiaohongshu": { "name": "我的小红书", "url": "https://..." },
    "douyin": { "name": "我的抖音", "url": "https://..." }
  },
  "net_follows": { "shipinhao": 5, "xiaohongshu": 12, "douyin": 4 },
  "works": {
    "shipinhao": [
      {
        "id": "wc-001",                     // 必填唯一键（同平台内不可重复；没 id 也可填 link 当 id）
        "publish_time": "2026-12-07 10:00", // 取前 10 位 YYYY-MM-DD 判断周期
        "title": "标题",
        "content": "正文",
        "link": "",                         // 视频号无公开链接可留空
        "exposure": 12500,
        "likes": 120,
        "comments": 18,
        "favorites": null,                  // 无收藏字段写 null
        "shares": 31,
        "cover": "covers/wc_001.jpg"        // 相对路径按 input.json 所在目录解析，可省略
      }
    ],
    "xiaohongshu": [],
    "douyin": []
  },
  "excluded": [
    { "platform": "小红书", "publish_time": "2026-12-08 09:00", "status": "仅自己可见", "title": "内部草稿", "reason": "私密测试" }
  ]
}
```

### `groups.json`

按选题把三个平台的 `id` 对应起来（某个平台没发就写 `null` 或不写该键）：

```json
{
  "groups": [
    {
      "id": "T01",
      "label": "本周主推选题",
      "items": { "shipinhao": "wc-001", "xiaohongshu": "xhs-001", "douyin": "dy-001" }
    },
    {
      "id": "T02",
      "items": { "xiaohongshu": "xhs-002", "douyin": "dy-002" }
    }
  ]
}
```

## 运行测试

```bash
pytest
```

测试全部基于 `tmp_path` 临时目录里的合成数据，覆盖：重复分配拦截、未知 ID 拦截、strict 未分组拦截、非 strict 未分组自动保留、分组乱序不影响周期数字、缺失收藏字段、`1.2万` 约数拒绝、控制字符清洗、环比计算和 4 张工作表回读。

## 已知边界与开发说明

- **分组质量取决于 `groups.json`**：工具保证“不重复、不遗漏、不写错 ID、算数准确”，但“这两条视频是不是同一个选题”仍需要运营同学判断后写入配置。
- **不抓取平台后台**：输入是你整理好的 JSON/CSV 转换后的 JSON。平台网页结构经常变、且存在账号风控，把“数据导出/整理”和“核对出表”分开反而更稳。
- **指标口径需使用者自律**：小红书“观看量”和抖音“播放量”口径并不完全等价，本工具按你填的 `exposure` 汇总，跨平台汇报时建议在 `title` 或「说明」里写清口径。
- **开发方式说明**：核心 Excel 版式和缩略图嵌入逻辑源于作者在真实新媒体运营岗位编写的周报脚本，开源版剥离了所有公司账号、真实数据与硬编码路径，重写分组与周期计算逻辑并补齐自动化测试；重构与测试编写过程中使用了 AI 编程助手辅助，全部测试均在本机真实执行通过。
