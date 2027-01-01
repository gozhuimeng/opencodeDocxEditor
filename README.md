# opencode-docx-editor

OpenCode V2 插件：用模型工具创建、读取、编辑、重写和视觉检查 Word 文档（`.docx`；旧版 `.doc` 只读）。

- **创建 / 编辑 `.docx`**：直接操作 OOXML（`jszip` + DOM），保真编辑时未改动的部件原样保留。
- **只读旧版 `.doc`**：纯 JS（`word-extractor`）提取文本；写入仅支持 `.docx`。
- **页面渲染检查**：把指定页渲染成 PNG 图片附件返回给模型，用于判断版式、样式与分页（可插拔渲染链）。
- **自动备份**：原地修改已有文件前，先把旧版本复制为 `<file>.bak`；写入采用临时文件 + 重命名的原子方式。
- **跨平台实现**（Windows / Linux / macOS）：运行时依赖均为 npm 包；需要外部程序的能力（Word / LibreOffice / 浏览器）按平台自动探测。

## 环境要求

| 能力 | 要求 |
|---|---|
| 运行环境 | OpenCode V2（`opencode` `>= 2.0.20 < 3.0.0`；开发与测试基线 `2.6.7`），Node.js ≥ 20 |
| `docx_create` / `docx_read` / `docx_edit` / `docx_rewrite` / 快捷工具 / `.doc` 只读 | 无需额外程序（纯 npm 依赖） |
| `docx_render_page` | 至少满足以下之一：① Windows + 已安装 Microsoft Word（`word-com`，保真度最高）；② 已安装 LibreOffice（`libreoffice`）；③ 可用的 Chromium/Chrome/Edge（`headless-html` 兜底，见下方「浏览器来源」） |
| `docx_export_pdf` | Microsoft Word（仅 Windows）或 LibreOffice；没有纯 JS 回退 |

## 安装

### 从 npm 安装

在项目目录的 `opencode.json(c)` 中加入包名：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": ["@zephyr.m/opencode-docx-editor"]
}
```

带选项的写法：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": [
    {
      "package": "@zephyr.m/opencode-docx-editor",
      "options": {
        "sofficePath": "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
        "rendererOrder": ["word-com", "libreoffice", "headless-html"]
      }
    }
  ]
}
```

### 本地目录加载（开发 / 调试）

把 `plugins` 指向插件目录（包含 `package.json` 与 `dist/index.js`）：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": ["/absolute/path/to/OpenCodeDocxEditor"]
}
```

配置修改后 OpenCode 会热重载插件，不需要重启。插件注册 `docx` 命名空间，共 9 个工具（`docx_render_page` 为直接工具，其余 8 个通过 Code Mode 调用，工具名统一带 `docx_` 前缀）。

## 快速开始

在会话里直接用自然语言描述任务即可，例如：

```text
用 docx 工具创建 docs/report.docx（A4、页边距 2cm），写入标题「项目报告」、两个小节、
一个 3 列的表格、页眉「第 {{page}} / {{pages}} 页」和页脚「内部资料」。

把 docs/report.docx 里的「旧方案」全部改成「新方案」，表格第 2 行第 3 列改为「已确认」，
然后渲染第 1 页看看版式是否正确。

把 docs/report.docx 导出为 PDF。
```

典型流程：

```
docx_create → docx_append_markdown / docx_edit / docx_add_table / docx_add_image
           → docx_read 检查内容与块序号
           → docx_render_page 看渲染效果（版式、样式、分页）
           → docx_edit 修正 → 再次渲染
           → docx_export_pdf（可选）
```

## 工具

| 工具 | 作用 |
|---|---|
| `docx_create` | 新建空白 `.docx`（内置 Heading1-6、Title、Subtitle、Quote、ListParagraph、TableGrid、FootnoteText、Header/Footer、TOC1-3 等样式），可设纸张/方向/页边距；已存在时需 `overwrite: true`（旧文件备份为 `.bak`）。 |
| `docx_read` | 读取文档：按 **1 起始的块序号** 列出段落/表格（`[1] H1: …`、`[2] P: …`、`[3] TABLE 3x3`），分节符段落标注为 `[section break: nextPage]` 等，以及节（纸张、边距、方向、分节符类型、页码起始/格式）、页眉页脚、批注、脚注、元数据。`detail: "runs"` 显示 run 级格式，`"outline"` 只看标题和表格；`from`/`to` 限定块范围；`include: ["styles"]` 列出段落/字符样式的显式属性（字号、粗斜体、颜色、字体、大纲级别、间距、缩进、basedOn/link）。`.doc` 只返回提取的纯文本。 |
| `docx_edit` | 批量保真编辑（见下方操作列表），顺序执行、全有或全无；失败时不写入文件。 |
| `docx_rewrite` | 重写模式：按 markdown 重新排版生成正文；默认复用原文档最后一节的页面设置，不保留页眉页脚/批注/脚注/自定义样式；默认覆盖原文件并备份，或用 `outputPath` 另存。 |
| `docx_append_markdown` | 快捷方式：在末尾（或指定块序号前）插入 markdown 片段。 |
| `docx_add_table` | 快捷方式：插入表格（首行为表头、加粗、浅色底、跨页重复）。 |
| `docx_add_image` | 快捷方式：插入图片段落（本地路径 / 绝对路径 / http(s) URL / base64 data URL；png、jpeg、gif、bmp、webp）。 |
| `docx_export_pdf` | 导出 PDF：Windows 优先调用本机 Microsoft Word（COM），否则使用 LibreOffice（`soffice --headless`）；默认输出到源文件旁的 `<名称>.pdf`，可用 `outputPath` 指定。 |
| `docx_render_page` | 把指定页渲染为 PNG 并以图片附件返回给模型（`pages`: `"1"`、`"2-4"`、`"1,3,5"`、`"all"`；`dpi` 默认 150，范围 72–300；`maxPages` 默认 5，最大 30）。以**直接工具**（`codemode: false`）注册，不经过 Code Mode 的 `execute`，使图片附件直接进入模型上下文；图片同时保存到文档同目录 `.docx-preview/<名称>/page-N.png`，必要时模型可对保存路径调用内置 `read` 工具查看。 |

## Markdown 语法（`docx_append_markdown` / `docx_rewrite` / `insert_markdown`）

- `#` … `######` → Heading1-6（带大纲级别，可被 TOC 收录）
- `**粗体**`、`*斜体*`、`***粗斜体***`、`~~删除线~~`、`` `行内代码` ``
- `[文字](https://…)` 外部超链接；`[文字](#书签名)` 内部锚点
- `![替代文本](路径){width=8cm height=5cm}` 图片（路径相对项目目录或绝对路径；宽高可省略，默认按原始尺寸适配版心；支持 http(s) URL 与 data URL）
- 无序/有序/嵌套列表（最多 9 级）、任务列表 `- [ ]` / `- [x]`
- GFM 管道表格（首行表头，支持 `:---` / `---:` / `:---:` 对齐）
- `> 引用`、`` ``` `` 围栏代码块、`---` 分隔线
- `$$…$$` 块级公式、`$…$` 行内公式（LaTeX 子集：`\frac`、`\sqrt[n]{}`、`^`、`_`、`\sum`/`\int`/`\prod` 带上下限、希腊字母与常用运算符、`\left(…\right)`、`\begin{matrix|pmatrix|bmatrix|vmatrix|cases|aligned}`、`\text`、`\mathbf`、`\mathrm`、`\mathbb{R}` 等）
- 单独一行 `[TOC]` → 目录域（打开文档时 Word/WPS 更新域后生成条目；`docx_read` 显示为 `{{TOC …}}`）
- 单独一行 `\pagebreak`（或 `\newpage`、`<!-- pagebreak -->`）→ 分页
- `{{page}}` / `{{pages}}` → PAGE / NUMPAGES 域（适合正文与页眉页脚）

## `docx_edit` 操作（`ops` 数组）

所有 `index` 均为 `docx_read` 显示的 1 起始块序号（段落与表格合计）；省略或 `"end"` 表示追加到末尾。多个操作按顺序执行，后面的操作看到前面操作的结果。长度单位：`spacing` 的 before/after 为 pt、line 为倍数；`indent`、`margins`、图片宽高、列宽为 cm（数字）或带单位字符串（`"12pt"`、`"1in"`、`"10mm"`）。颜色为 `"RRGGBB"`。

| op | 参数 |
|---|---|
| `insert_markdown` | `{index?, markdown, style?}` |
| `insert_heading` | `{index?, level 1-6, text}`（text 支持行内 markdown） |
| `insert_paragraph` | `{index?, text \| markdown \| runs, style?, align?, spacing?, indent?, outlineLevel? 0-8, bold?, italic?, underline?, strike?, color?, size?, font?, highlight?, bullet?, numbered?}` |
| `update_paragraph` | `{index, text \| markdown \| runs?, style?, align?, spacing?, indent?, outlineLevel?, pageBreakBefore?, keepNext?, keepLines?, borderBottom?, shading?, clearDirectFormatting?, clearRunFormatting?, keepParagraphProps?, keepRunProps?}`（支持 `null` 删除属性/元素，如 `indent: null`、`indent: {firstLine: null}`） |
| `delete_block` | `{index, count?}` |
| `replace_text` | `{find \| regex, replace, matchCase? true, all? true, index?, occurrence?, trackChanges?, author?}`（regex 替换支持 `$1..$9`） |
| `format_text` | `{index?, find \| regex?, occurrence?, all?, formatting:{bold?,italic?,underline?,strike?,color?,size?,font?,highlight?,superscript?,subscript?,clear?}}`（省略 find/regex 作用于整段；布尔 `false` 显式取消格式） |
| `set_paragraph_style` | `{index, style?, align?, spacing?, indent?, outlineLevel?, pageBreakBefore?, keepNext?, keepLines?, borderBottom? \| null, shading? \| null, clearDirectFormatting?, clearRunFormatting?, keepParagraphProps?, keepRunProps?}`（`clearDirectFormatting: true` 先清除直接 paragraph 属性（保留 `pStyle`/`sectPr`）与 run 级直接格式（默认保留 `rStyle`），再套用本次传入的样式/属性；也可传数组如 `["indent","spacing","bold"]` 只清指定项） |
| `update_style` | `{styleId? \| name?, type?, name?, basedOn?, next?, link?, uiPriority?, qFormat?, customStyle?, builtIn?, default?, outlineLevel?, paragraph?:{align, spacing, indent, keepNext, keepLines, pageBreakBefore, borderBottom, shading, outlineLevel}, run?:{bold, italic, underline, strike, color, size/fontSize, font, highlight, superscript, subscript, vertAlign, shading, style}, removeParagraphProps?, removeRunProps?, updateLinkedStyle?}`（upsert：按 `styleId` 或 `name`（不区分大小写，可匹配本地化内置样式如 `styleId="2", name="heading 2"`）查找，不存在则创建；增量更新保留未传入属性；同步更新链接字符样式如“标题 2 Char”） |
| `insert_table` | `{index?, rows: string[][], header? true, style?, columnWidths?, alignments?, align?}` |
| `update_table_cell` | `{index (表格块), row (1 起始), col (1 起始), markdown \| text}` |
| `add_table_row` | `{index, values: string[], position?}`（position 为插入到该行之前；默认追加） |
| `delete_table_row` | `{index, row}`（删除最后一行会移除整张表） |
| `merge_table_cells` | `{index, row, col, rowSpan?, colSpan?}`（被合并单元格的内容追加到左上角单元格） |
| `insert_image` | `{index?, image, width?, height?, align?, alt?}` |
| `insert_page_break` | `{index?}` |
| `remove_page_breaks` | `{index, scope? "all"\|"start"}`（删除段落内 run 级分页符；`start` 只删段首可见文本之前的分页符；清理变空的 run，保留段落） |
| `insert_section` | `{index, type? nextPage\|continuous\|evenPage\|oddPage, page?:{size?, orientation?, margins?}, pageNumberStart?, pageNumberFormat?, inheritPageNumbering? false}`（从该块开始新节；page 设置作用于新节；新节默认不继承旧节页码起始/格式，`inheritPageNumbering: true` 可保留） |
| `set_page_setup` | `{section? "all"\|"last"\|n, size?, orientation?, margins?}`（默认 all） |
| `set_page_numbering` | `{section? "all"\|"last"\|n, start? 0-32767 \| null, format? decimal\|lowerRoman\|upperRoman\|lowerLetter\|upperLetter\|chineseCounting\|chineseCountingThousand\|… \| null, clear? true}`（写入所选节的 `w:pgNumType`；`null` 删除对应属性；`clear: true` 删除整个页码设置） |
| `set_header` / `set_footer` | `{content, type? default\|first\|even, section? "all"\|"last"\|n}`（content 支持 markdown 与 `{{page}}`、`{{pages}}`；空字符串生成空白页眉/页脚） |
| `insert_toc` | `{index?, minLevel? 1, maxLevel? 3, placeholder?, requireHeadings? false}`（同时开启打开时更新域；返回 `headingCounts`/`headingsInRange`，目标级别无标题时仍插入但带 `warning`，`requireHeadings: true` 时报错） |
| `add_bookmark` | `{index, name, find? \| regex?}`（包裹匹配文本或整段） |
| `add_comment` | `{index, find? \| regex?, comment, author?, initials?}` |
| `add_footnote` | `{index, find? \| regex?, footnote}`（引用放在匹配文本之后或段末） |
| `insert_formula` | `{index?, latex? \| omml?, display? true}` |
| `set_watermark` | `{text, color?, opacity?, rotation?, fontSize?, font?, section?}`（写入所选节使用的默认页眉，保留原页眉内容） |

### 保真编辑说明

- 直接修改 `word/document.xml` 等 OOXML 部件，其余部件（媒体、主题、未知扩展）原样保留。
- `replace_text` / `format_text` 在可行时会拆分 run 以保留未匹配部分的格式；跨超链接等容器的替换会退化为逐 run 文本替换。`trackChanges: true` 对普通 run 生成标准 `w:ins` / `w:del`（带作者与时间）。
- 如某操作失败，整批操作都不会写入磁盘；错误信息包含操作序号、原因与修复提示（`Hint:`）。

## 页面渲染（`docx_render_page`）

可插拔渲染链，`renderer: "auto"` 时按 `rendererOrder` 选择第一个可用后端；指定 `renderer` 时只用该后端（不可用会报错并给出原因与修复提示）：

| 后端 | 平台 | 保真度 | 依赖 | 说明 |
|---|---|---|---|---|
| `word-com` | 仅 Windows | 最高（由 Word 导出 PDF 再栅格化为 PNG） | 已安装 Microsoft Word（桌面版）+ PowerShell | 通过 COM 自动化只读打开副本、`ExportAsFixedFormat` 导出 PDF，不修改原文件 |
| `libreoffice` | Windows / Linux / macOS | 高 | 已安装 LibreOffice（`soffice`） | `soffice --headless --convert-to pdf`，使用独立临时用户配置目录，不干扰正在运行的 LibreOffice |
| `headless-html` | Windows / Linux / macOS | 中（近似版式） | `playwright-core` + Chromium | docx → HTML/CSS → Paged.js 分页 → 无头 Chromium 截图；每个节单独分页以支持不同纸张/方向/页眉页脚 |

- **浏览器来源（仅 `headless-html`）**：`browserPath` 选项 / `DOCX_BROWSER_EXECUTABLE` / `HBT_EXECUTABLE` → 用户级 Playwright 浏览器缓存（Linux `~/.cache/ms-playwright`、Windows `%LOCALAPPDATA%\ms-playwright`、macOS `~/Library/Caches/ms-playwright`，可用 `PLAYWRIGHT_BROWSERS_PATH` 覆盖；优先 `chromium_headless_shell-*`，其次 `chromium-*`，与 `headless-browser-toolkit` skill 共用同一份缓存）→ 系统 Chrome / Edge / Chromium。找不到浏览器时直接报错并提示 `npx playwright install chromium --only-shell`（不会自动下载）。
- **页面图片如何到达模型**：`docx_render_page` 以直接工具（`codemode: false`）注册，工具结果包含 JSON 文本摘要和 `{type:"file", mime:"image/png", uri:"data:image/png;base64,…"}` 图片附件，具备视觉输入能力的模型可直接看到页面图片。若当前客户端/模型未展示附件，摘要中的 `saved` 列出了保存的 PNG 路径，模型可调用内置 `read` 工具读取图片（`read` 会把图片传给模型）。
- **输出位置**：默认保存到 `<文档目录>/.docx-preview/<文档名>/page-N.png`，可用 `outputDir` 指定；`maxPages` 截断时摘要会带 `truncationNote`。
- `headless-html` 局限：复杂元素（文本框、浮动图形、艺术字、图表、水印）不绘制或为近似；目录显示为占位文本；公式显示为线性文本；页眉页脚渲染为文本、页码域按实际分页正确显示；字体依赖系统已装字体（Linux/WSL 建议安装中文字体）。排版分页结果仅供样式自检，可能与 Word 有细微差异；需要与 Word 一致时使用 `word-com` 或 `libreoffice` 后端。
- 每次渲染都基于磁盘上的最新文件重新计算分页；渲染本身不修改文档。

## 配置项

| 选项 | 默认 | 说明 |
|---|---|---|
| `sofficePath` | 自动探测 | LibreOffice 可执行文件路径（也读环境变量 `DOCX_SOFFICE_PATH`）；自动探测 PATH 与 Windows/macOS/Linux 常见安装位置。 |
| `browserPath` | 自动探测 | Chromium/Chrome/Edge 可执行文件路径（也读 `DOCX_BROWSER_EXECUTABLE` / `HBT_EXECUTABLE`）。 |
| `rendererOrder` | `["word-com","libreoffice","headless-html"]` | `docx_render_page` 自动模式的后端顺序。 |
| `pdfRendererOrder` | `["word-com","libreoffice"]` | `docx_export_pdf` 自动模式的后端顺序。 |
| `disableWordCom` | `false` | 设为 `true` 跳过 Windows Word COM 探测。 |
| `timeoutMs` | 后端默认（120–180 秒） | 外部转换超时（毫秒）。 |

## 限制

- 旧版二进制 `.doc` 只能读取文本（纯 JS），不能编辑/创建/渲染；页面渲染 `.doc` 需要 LibreOffice 或 Word（它们可直接读 `.doc`）。
- `docx_export_pdf` 无纯 JS 回退，必须安装 Microsoft Word（Windows）或 LibreOffice。
- `docx_rewrite` 是按 markdown 重新排版的「重写模式」，只沿用源文档最后一节的页面设置，不保留页眉页脚、批注、脚注、修订与自定义样式；需要保留这些内容时请用 `docx_edit`。
- `[TOC]` 目录域需要 Word/WPS 更新域后才有条目（`headless-html` 预览中显示占位文本）。
- 公式支持 LaTeX 常用子集；复杂公式可直接传 `omml` 原始 XML（`insert_formula`）。`headless-html` 预览中公式显示为线性文本。
- 页眉页脚、批注、脚注、修订等通过 OOXML 直接写入，建议用 `docx_render_page` 做版式自检并在 Word/WPS 中打开确认最终效果。

## 开发与测试

```bash
npm install
npm test        # node --test test/  （37 项：核心 / 工具 / 渲染）
npm run build   # esbuild 打包 src/plugin.js → dist/index.js（外部依赖不打包）
npm pack        # 生成 npm 发布包（prepack 会自动 build）
```

- 渲染相关测试需要本机有 Playwright 缓存的 Chromium（没有时自动跳过）；`.doc` 真实文件测试在本机找不到 `.doc` 样例时自动跳过。
- 运行时 npm 依赖：`jszip`、`@xmldom/xmldom`、`word-extractor`、`playwright-core`、`pagedjs`、`pdfjs-dist`、`@napi-rs/canvas`；`@opencode/plugin` 为 OpenCode 插件 API 依赖。`esbuild`、`mammoth` 仅用于构建/测试。
- 自动化测试与手工回归在 Linux + OpenCode 2.6.7 环境完成。

## 许可

[MIT](./LICENSE) © 2027 Zephyr.M.
