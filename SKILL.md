---
name: report-workpaper
description: >
  把券商研究报告的每一段话找到网络数据来源，做成 Excel 底稿（左侧报告段落截图，
  右侧来源网页截图+红框高亮支撑句+可点击标题链接，逐行对齐）。半自动：逐段联网搜索、
  列候选给用户确认，再截图组装。表格内容单独建 sheet 写来源。
  触发：底稿、做底稿、数据来源、报告找来源、research workpaper、source check、
  把报告每段找来源、合规底稿。
metadata:
  author: lihonghao
  version: "0.1"
---

# report-workpaper · 研报底稿生成

把一份 `.docx` 研报的某一章/节，逐段找到网络数据来源，产出一个 Excel **底稿**：

```
┌──────────────────────┬───┬─────────────────────────────────────────────┐
│  左：报告段落截图       │   │  右：证据列 —— 每一句话一个来源，从左到右依次排    │
│  (红色小标题+加粗首句)  │   │  句1来源→ 句2来源→ 句3来源→ …（每个上方=可点击标题）│
│  一段 = 一个横向条带     │   │  红框圈出该句在原文里的支撑文字                  │
└──────────────────────┴───┴─────────────────────────────────────────────┘
```
**排布规则（用户定义，务必遵守）**：左侧报告内容**从上往下**逐段排；右侧证据**从左到右**
依次放——**报告里的每一句话**配一个来源截图，按句子顺序左→右排满；这一段所有句子都有来源后，
再下移到下一段重复。一段有 N 个可考证句子 → 右侧就有 N 个来源横向并排。
- 每个三级小节（如 4.3.1）= 一个 sheet，sheet 名即小节号。
- 节内的**表格/图**另起 sheet（sheet 名=表/图标题），单独写来源（见 Phase 2）。

## 何时不需要来源
报告里**作者自己的判断/框架/观点**（"我们认为""我们看好""基于国联民生研究框架"）
没有外部来源，跳过即可。**需要找来源的是事实/数据类表述**：具体数字、占比、时间、
政策、公司动态、第三方测算。先判断每段是否是"可外部验证的事实"，再去找来源。

## 环境依赖（本机已具备）
`python3` + `openpyxl` + `Pillow` + `playwright`(python) + 已装 chromium。无需 LibreOffice。
联网遵循用户的 **web-access** 规则：搜索用 `WebSearch`；截图用本 skill 的
`capture_source.py`（自带 headless chromium）；登录态/反爬站点（微信公众号、小红书、
登录后 PDF）→ 让 Chrome 开 `--remote-debugging-port=9222`（或经 web-access 开启），
再给 `capture_source.py` 传 `--cdp http://localhost:9222` 复用用户已登录浏览器。

**脚本路径（关键，全局可用）**：本 skill 可在任何项目/目录触发。运行下面命令前先固定路径——
```bash
SK="$HOME/.claude/skills/report-workpaper/scripts"   # 或 ${CLAUDE_SKILL_DIR}/scripts
```
下文命令里的 `scripts/X.py` 一律按 `python3 "$SK/X.py"` 来跑（不要假设当前目录就是 skill 目录）。
所有产物（截图、manifest、xlsx）写到**当前工作的项目目录**里，不要写进 skill 目录。

> 换机器/换系统时：需自行装 `openpyxl/Pillow/playwright`+chromium，并确认有中文字体
> （本机用 macOS 自带 PingFang SC；Linux/Windows 需改 `render_paragraphs.py` 字体）。

---

## 工作流（半自动·逐段确认）

### Step 1 — 选定章节
```bash
python3 scripts/extract_report.py REPORT.docx --list-headings
```
把树状目录给用户，确认要做哪一节（如「4.3 缺电」）。标题样式按 styles.xml 的
outlineLvl 识别（0/1/2=H1/H2/H3），跨报告通用。

### Step 2 — 抽取该节正文
```bash
python3 scripts/extract_report.py REPORT.docx --h2-contains 缺电 --label 4.3 \
        --out section.json
```
得到 `section.json`：每个小节(4.3.1/4.3.2…)的标题、各段正文(含逐 run 粗体)、
以及节内出现的图/表标题（供 Phase 2 建表格 sheet）。

### Step 3 — 渲染左侧报告段落截图
```bash
python3 scripts/render_paragraphs.py section.json --outdir left_imgs/ \
        --out-manifest left_manifest.json
```
每段渲染成 PNG（红色小标题+加粗首句+两端对齐正文，仿报告样式；dpr=3 高清）。

### Step 3.5 — 逐句覆盖清单（确保不漏句）
```bash
python3 scripts/split_sentences.py section.json --out coverage.json
```
把每段切成句子并标 factual/opinion，作为找源清单——**报告里每一句话都要在右侧有对应来源**，
按句序左→右排满该段，再下移。纯观点/本所判断句（"我们认为/看好"）可跳过。

### Step 4 — 逐句找来源（**与用户确认**）
对每个 factual 句子（不只是每段）：
1. 用 `WebSearch` 搜该句的关键数字/事实。**密集查找时可并行派多个 general-purpose / Explore
   agent**，每个包 1 个事实点，要求其**实际抓取页面核实"逐字短语真实存在"**再回传 URL+短语。
2. **给用户列候选来源**（标题+链接+说明支撑哪一句），让用户挑/否决/补链接（半自动核心，不替用户拍板）。
3. 确定**红框高亮的原文句子**：必须是来源网页里**逐字存在**的短句（含数字，如「5,427 data centers」
   「65GW」「doubles roughly every five months」）。注意全角/半角、"基荷"≠"基础负荷"、花引号；
   `WebFetch` 返回的"原文"常被改写，截图前最好先核页面真实文字。
4. 截图（CDP 抓取，自带红框）：
```bash
python3 scripts/capture_source.py --url URL --out src_imgs/431_p1s2_xxx.png \
   --title "来源标题 [S2]" \
   --highlight "逐字支撑句1" --highlight "逐字支撑句2"
   # 登录态站点加： --cdp http://localhost:9222（复用已登录 Chrome）
   # 找不到精确句时加 --full 出整页图，红框留给用户手标
```
只截 highlight 所在**区域**（CDP `Page.captureScreenshot` clip，dpr=3）：图小而清晰，且能扛
广告/无限滚动页（不会卡在 full_page "waiting for fonts"）。返回 JSON 报 `matched`/`unmatched`，
没命中就换更短的逐字片段重试。

### Step 5 — 组装底稿 + 预览
把每段拼进 manifest（schema 见下），然后：
```bash
python3 scripts/build_workpaper.py build_manifest.json --out 底稿_4.3.xlsx \
        --preview-dir preview/
```
`preview/preview_<label>.png` 是**所见即所得预览图**（和 Excel 同坐标），先给用户看，
确认无误再交付 `.xlsx`。

### Phase 2 — 表格 sheet（暂缓，按需开启）
节内每个表/图另起 sheet（名=表/图标题），把表格每一格/每条数据的来源写进去；
在对应正文 sheet 用 `{"type":"sheet","title":"见表: …","target":"<表sheet名>"}`
建跨表跳转链接。当前版本先做文字+图片，表格按用户节奏再加。

---

## build_manifest.json schema
```json
{
  "section_label": "4.3",
  "section_title": "缺电：逻辑持续演绎 海内外算力景气共振",
  "sheets": [
    {
      "label": "4.3.1",
      "title": "北美缺电背景：需求端大幅增长与供给端多重约束的失衡",
      "rows": [
        {
          "left_img": "/abs/left_imgs/4.3.1_p1.png",
          "sources": [
            {"title": "来源标题（会做成可点击链接）",
             "url": "https://…",
             "img": "/abs/src_imgs/431_p1_xxx.png"}
          ]
        },
        {"left_img": "/abs/left_imgs/4.3.1_p2.png", "sources": []}
      ]
    }
  ]
}
```
- 一段未找到来源 → `"sources": []`（底稿会留白，提示待补）。
- 一段多来源 → `sources` 多个，右侧自动横向并排。
- 跨表链接 → 源对象用 `{"type":"sheet","title":"见表: 表10","target":"表sheet名"}`（无 img）。

## 布局参数（scripts/build_workpaper.py 顶部常量，可调）
`LW` 左图宽 / `SW` 来源图宽 / `GAP`,`SGAP` 间距 / `TITLE_H` 标题带高 / `ROW_GAP` 段间距。
像素网格 `ROW_PX=20`,`COL_PX=64`=**正常大小单元格**（width=(COL_PX-5)/7 精确映射回像素）；
`showGridLines=True` 显示网格线，底稿看起来就是普通表格。图片用 twoCellAnchor 锚真实单元格
+ 子单元格 EMU 偏移定位，所以格子大小不影响图片对齐。段间分隔线 `SEP_SIDE`=红色 medium。

## 已知限制（用户已确认可接受）
- **微信公众号 / 小红书**：这两类来源**不需要**，直接跳过，不必为它们费力截图。
- **PDF 来源**：chromium 能打开但 PDF 阅读器里无法逐字定位红框 → 用 `--full` 出整页图，
  红框留给用户手标即可，不必强求自动框选。
- **来源优先级**：除了**国内券商友商研报（同业研报，如东吴/中信等）不能引**，其余来源
  （官方/外媒/IEA/大行/公司财报/行业媒体/199IT/前瞻网/OFweek 等）都可以。

## 注意事项
- **来源必须真实且确实支撑该句**——这是合规底稿，宁缺毋滥；找不到就留 `sources:[]`（底稿留白=待补），
  绝不编造链接。不确定就列候选给用户判断。
- 红框靠"逐字匹配"实现：`--highlight` 必须用来源页里**真实存在的原文**（注意全角/半角、"基荷"≠"基础负荷"、
  花引号等），不是报告里的转述。`WebFetch` 返回的"原文"可能是改写过的，截图前最好先核一遍页面真实文字。
- **图片锚定（关键，勿回退）**：组装时图片必须用 `twoCellAnchor` 锚到**真实单元格**（见
  build_workpaper.py `cell_marker`）。早期版本用 `oneCellAnchor` 锚 A1+大像素偏移，macOS
  Excel/Numbers 会把偏移**截断**导致所有图挤在左上角重叠——已修复，不要改回去。
- **截图勿用 full_page**：高 dpr 下整页截图会变成上亿像素（PIL 解压炸弹）且广告页会卡
  "waiting for fonts"。capture_source.py 已改用 **CDP `Page.captureScreenshot` + clip**
  只截高亮区域（dpr=3，小而清晰、不卡）——不要改回 full_page。
- 大文件：原始底稿可能上百 MB（满是截图），新建独立 `.xlsx`，不要直接改用户的原文件。
- 渲染/截图字体用 PingFang SC（macOS 自带）；换机器需确认中文字体。

## 待办（低优先，暂缓）
- 单段来源过多（5+）时右侧超宽，可加自动换行；manifest 改相对路径提升可移植性；
  跨平台中文字体回退；URL 格式校验。这些不影响当前 macOS 单机使用。
