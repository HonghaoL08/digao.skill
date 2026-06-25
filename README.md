# 底稿.skill — 研报底稿生成器（Claude Code Skill）

把券商研究报告的**每一句话**找到网络数据来源，自动做成一份 Excel **底稿**：
左侧是报告段落截图，右侧是来源网页截图（红框圈出支撑该句的原文）+ 可点击的标题链接，
左右逐行对齐。这是把"给报告每段标注数据来源"这件枯燥的合规工作自动化的工具。

```
┌──────────────────────┬───┬─────────────────────────────────────────────┐
│  左：报告段落截图       │   │  右：证据列 —— 每一句话一个来源，从左到右依次排    │
│  (红色小标题+加粗首句)  │   │  句1来源→ 句2来源→ 句3来源→ …（每个上方=可点击标题）│
│  一段 = 一个横向条带     │   │  红框圈出该句在原文里的支撑文字                  │
└──────────────────────┴───┴─────────────────────────────────────────────┘
```

每个三级小节（如 4.3.1）= 一个 sheet；节内的表格/图另起 sheet 单独写来源。

## 工作流（半自动·逐句确认）

1. **选节** — `extract_report.py --list-headings` 列出目录，确认要做哪一节。
2. **抽正文** — `extract_report.py --h2-contains <关键词> --label 4.3` → `section.json`（按 docx
   `outlineLvl` 识别标题层级，跨报告通用，含逐 run 粗体）。
3. **渲左侧** — `render_paragraphs.py` 把每段渲染成仿报告样式的 PNG（红标题+加粗首句+两端对齐，dpr=3）。
4. **逐句清单** — `split_sentences.py` 把每段切句、标 factual/opinion，确保**每句都被覆盖**。
5. **找源截图** — 对每个 factual 句子联网搜索、列候选给用户确认；`capture_source.py` 打开链接、
   在支撑句上**自动画红框**、用 CDP 只截该区域（dpr=3，小而清晰，扛广告/无限滚动页）。
6. **组装** — `build_workpaper.py` 拼成 Excel 底稿 + 所见即所得 PNG 预览（图片用 `twoCellAnchor`
   锚真实单元格，正常网格+网格线，段间红色分隔线）。

## 安装

```bash
git clone <this-repo> ~/.claude/skills/report-workpaper
```

> 目录名建议用 `report-workpaper`（与 SKILL.md 的 `name:` 一致）；Claude Code 会自动发现
> `~/.claude/skills/*/SKILL.md`。触发词：`/report-workpaper`、"做底稿"、"数据来源"。

## 依赖

```bash
pip install openpyxl pillow playwright
playwright install chromium
```

- 中文字体：本仓库默认用 macOS 自带 **PingFang SC**。Linux/Windows 需在
  `scripts/render_paragraphs.py` 与 `build_workpaper.py` 里改成本机可用的中文字体。
- 联网截图默认自带 headless chromium；登录态/反爬站点可让 Chrome 开
  `--remote-debugging-port=9222`，给 `capture_source.py` 传 `--cdp http://localhost:9222`
  复用已登录浏览器。

## 脚本一览

| 脚本 | 作用 |
|------|------|
| `extract_report.py`   | docx → 小节/段落/逐句(含粗体) 结构 JSON |
| `render_paragraphs.py`| 报告段落 → 仿报告样式 PNG（左侧） |
| `split_sentences.py`  | 切句 + 逐句覆盖清单（确保不漏句） |
| `fetch_verbatim.py`   | 取页面**逐字正文**（Jina Reader，免 key）→ 校验红框短语真实存在 |
| `capture_source.py`   | 打开来源 URL → 逐字定位支撑句 → 自动红框 → **贴着句子的紧凑列裁剪**截图 |
| `build_workpaper.py`  | manifest → 组装 xlsx + PNG 预览（逐行对齐） |

详细命令与 manifest schema 见 [`SKILL.md`](./SKILL.md)。

## 设计要点 / 踩过的坑

- 图片必须用 `twoCellAnchor` 锚到真实单元格——用 `oneCellAnchor` 锚 A1+大像素偏移会被
  macOS Excel/Numbers 截断，所有图挤左上角重叠。
- 截图不要用 full_page——高 dpi 下整页会变成上亿像素（PIL 解压炸弹），广告页还会卡
  "waiting for fonts"。改用 CDP `Page.captureScreenshot` + clip 只截高亮区域。
- **裁剪要紧贴句子**：横向裁到高亮所在的正文列、纵向只取高亮行+上下少量上下文。底稿里源图按固定宽展示，
  屏幕字号 ≈ 网页字号 × 展示宽 ÷ 裁剪宽——整页宽裁会把字缩到看不清。多个相距远的短语**拆成多张**。
- 红框靠"逐字匹配"实现：`--highlight` 要用来源页里**真实存在的原文**（注意全角/半角、花引号；
  `WebFetch`/搜索返回的"原文"常被改写）。先用 `fetch_verbatim.py`（Jina Reader）取逐字正文再挑短语。
- **隐藏 tab / 滚动渐显动画**的文字在 DOM 里匹配得到、却截出空白——逐张抽检，必要时换干净的源页。

## License

MIT © 2026 Honghao Li
