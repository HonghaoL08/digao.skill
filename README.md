# 底稿.skill — 研报底稿生成器（Codex / Claude Code Skill）

当前版本：**v0.3.4**，2026-11-01 同步自本机 `report-workpaper` 技能。

为券商研究报告中**需要溯源的事实性表述**找到网络数据来源，做成一份 Excel **底稿**：
左侧是报告段落截图，右侧是来源网页截图（红框圈出支撑该句的原文）+ 可点击的标题链接，
左右逐行对齐。这是把"给报告每段标注数据来源"这件枯燥的合规工作自动化的工具。

```
┌──────────────────────┬───┬─────────────────────────────────────────────┐
│  左：报告段落截图       │   │  右：证据列 —— 每个事实一个来源，从左到右依次排    │
│  (红色小标题+加粗首句)  │   │  句1来源→ 句2来源→ 句3来源→ …（每个上方=可点击标题）│
│  一段 = 一个横向条带     │   │  红框圈出该句在原文里的支撑文字                  │
└──────────────────────┴───┴─────────────────────────────────────────────┘
```

每个三级小节（如 4.3.1）= 一个 sheet；节内的表格/图按需另起 sheet 单独写来源。

研究观点、投资建议和研究团队自身框架无需配源；混合句只核其中的数据和事件。收入、利润、股权等财务数据按本技能的既有约定由 iFinD / Wind 单独溯源；订单、定点、产品和公司事件仍需核验。仅要求“原文+来源”时，不自动增加核查表或备注。完整边界见 `SKILL.md`。

## 工作流（半自动·逐句确认）

1. **选节** — `extract_report.py --list-headings` 列出目录，确认要做哪一节。
2. **抽正文** — `extract_report.py --h2-contains <关键词> --label 4.3` → `section.json`（按 docx
   `outlineLvl` 识别标题层级，跨报告通用，含逐 run 粗体）。
3. **渲左侧** — `render_paragraphs.py` 把每段渲染成仿报告样式的 PNG（红标题+加粗首句+两端对齐，dpr=3）。
4. **逐句清单** — `split_sentences.py` 把每段切句、标 factual/opinion；人工复核范围，确保**需核事实不漏项**。
5. **找源截图** — 对每个 factual 句子联网搜索、列候选给用户确认；`capture_source.py` 打开链接、
   在支撑句上**自动画红框**、用 CDP 只截该区域（dpr=3，小而清晰，扛广告/无限滚动页）。
6. **组装** — `build_workpaper.py` 拼成 Excel 底稿 + 所见即所得 PNG 预览（图片用 `twoCellAnchor`
   锚真实单元格，正常网格+网格线，段间红色分隔线）。

## 安装

在目标目录尚不存在时，按使用的工具选择一种安装方式。

Codex（与本机技能安装路径一致）：

```bash
git clone https://github.com/HonghaoL08/digao.skill.git ~/.codex/skills/report-workpaper
```

Claude Code：

```bash
git clone https://github.com/HonghaoL08/digao.skill.git ~/.claude/skills/report-workpaper
```

目录名使用 `report-workpaper`，与 `SKILL.md` 的 `name:` 一致。加载技能后，可用“做底稿”“给报告事实找来源”等指令调用。脚本路径以当前加载的 `SKILL.md` 所在目录为准，产物写入当前项目目录。

## 依赖

在克隆后的仓库目录中运行（可在自己的 Python 虚拟环境中安装）：

```bash
python3 -m pip install -r requirements.txt
python3 -m playwright install chromium
```

- 中文字体：macOS 优先使用自带 PingFang SC；Linux 已提供 Noto Sans CJK SC 等回退，需要系统安装相应字体。Windows 的预览字体和文件编码尚未完整验证。
- 联网截图默认使用独立的无头 Chromium；`--cdp` 仅连接已有且获准的浏览器调试会话，具体访问方式遵循当前工具环境。
- Jina Reader 用于获取公开网页正文，`JINA_API_KEY` 可选。正文匹配仅用于初筛，需检查 `matched`、`unmatched`、`fold_only`，并在实际来源页面和截图中复核。
- PDF 取证可选使用 Poppler（`pdftotext` / `pdftoppm`）；完整工作流需要当前会话提供联网搜索能力。

## 本次同步内容

- 明确事实、研究观点、投资建议及财务数据的溯源边界，并保留原文的期间、统计范围和事件状态。
- 加入 Codex 环境适配、Linux 中文字体回退，以及区分网络限制与网页拦截的错误提示。
- 截图保留未标注原图和定位信息；在截图后复核布局，按实际像素比例绘制红框，识别裁切越界和布局不稳定。
- `capture_ok` 仅表示截图成功；`ok` 不代表来源在实质上足以支撑报告事实，仍需人工判断与目视检查。

## 脚本一览

| 脚本 | 作用 |
|------|------|
| `extract_report.py`   | docx → 小节/段落/逐句(含粗体) 结构 JSON |
| `render_paragraphs.py`| 报告段落 → 仿报告样式 PNG（左侧） |
| `split_sentences.py`  | 切句 + 待核事实初筛清单（需人工复核） |
| `fetch_verbatim.py`   | 获取页面正文（Jina Reader）→ 初筛红框短语匹配情况 |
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
