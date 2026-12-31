# opencode-docx-editor

OpenCode V2 插件：用模型工具创建、读取、编辑、重写和视觉检查 Word 文档。

- **创建 / 编辑 `.docx`**：直接操作 OOXML（`jszip` + DOM），保真编辑时未改动的部件原样保留。
- **只读旧版 `.doc`**：纯 JS（`word-extractor`）提取文本；写入仅支持 `.docx`。
- **页面渲染检查**：把指定页渲染成 PNG 作为工具结果附件返回给模型（可插拔渲染链）。
- **自动备份**：原地修改前把旧文件复制为 `<file>.bak`。
- 纯 Node/TS 运行时（ESM，Node ≥ 20），Windows / Linux / macOS 通用。

## 加载插件

在项目目录的 `opencode.json(c)` 里加入插件目录（或发布后的包名）：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": [
    "/absolute/path/to/OpenCodeDocxEditor"
  ]
}
```

带选项的写法：

```jsonc
{
  "plugins": [
    {
      "package": "/absolute/path/to/OpenCodeDocxEditor",
      "options": {
        "sofficePath": "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
        "browserPath": "",
        "rendererOrder": ["word-com", "libreoffice", "headless-html"],
        "disableWordCom": false,
        "timeoutMs": 180000
      }
    }
  ]
}
```

插件注册 `docx` 命名空间，工具名带前缀（`docx_create`、`docx_read` …）。

## 工具

| 工具 | 作用 |
|---|---|
| `docx_create` | 新建空白 `.docx`（内置 Heading1-6、Title、Subtitle、Quote、ListParagraph、TableGrid、FootnoteText、Header/Footer、TOC1-3 等样式），可设纸张/方向/页边距；已存在时需 `overwrite: true`（旧文件备份为 `.bak`）。 |
| `docx_read` | 读取文档：按 **1 起始的块序号** 列出段落/表格（`[1] H1: …`、`[2] P: …`、`[3] TABLE 3x3`），以及节（纸张、边距、分栏方向）、页眉页脚、批注、脚注、元数据。`detail: "runs"` 显示 run 级格式，`"outline"` 只看标题和表格；`from`/`to` 限定块范围。`.doc` 只返回提取的纯文本。 |
| `docx_edit` | 批量保真编辑（见下方操作列表），顺序执行、全有或全无；失败时不写入文件。 |
| `docx_rewrite` | 重写模式：按 markdown 重新排版生成正文；默认复用原文档页面设置，不保留页眉页脚/批注/脚注/自定义样式；默认覆盖原文件并备份，或用 `outputPath` 另存。 |
| `docx_append_markdown` | 快捷方式：在末尾（或指定块序号前）插入 markdown 片段。 |
| `docx_add_table` | 快捷方式：插入表格（首行为表头、加粗、浅色底、跨页重复）。 |
| `docx_add_image` | 快捷方式：插入图片段落（本地路径 / 绝对路径 / http(s) URL / data URL；png、jpeg、gif、bmp、webp）。 |
| `docx_export_pdf` | 高保真导出 PDF：Windows 优先调用本机 Microsoft Word（COM），否则使用 LibreOffice（`soffice --headless`）。 |
| `docx_render_page` | 把指定页渲染为 PNG 并以图片附件返回给模型（`pages`: `"1"`、`"2-4"`、`"1,3,5"`、`"all"`；`dpi` 默认 150；`maxPages` 默认 5）。以**直接工具**（`codemode: false`）注册，不经过 Code Mode 的 `execute`，保证图片附件进入模型上下文；图片同时保存到文档同目录 `.docx-preview/<名称>/page-N.png`，必要时可让模型用内置 `read` 工具读取这些路径查看。 |

典型流程：

```
docx_create → docx_append_markdown / docx_edit / docx_add_table / docx_add_image
           → docx_read 检查内容与块序号
           → docx_render_page 看渲染效果（版式、样式、分页）
           → docx_edit 修正 → 再次渲染
           → docx_export_pdf（可选）
```

## Markdown 语法（`docx_append_markdown` / `docx_rewrite` / `insert_markdown`）

- `#` … `######` → Heading1-6（带大纲级别，可被 TOC 收录）
- `**粗体**`、`*斜体*`、`***粗斜体***`、`~~删除线~~`、`` `行内代码` ``
- `[文字](https://…)` 外部超链接；`[文字](#书签名)` 内部锚点
- `![替代文本](路径){width=8cm height=5cm}` 图片（路径相对项目目录；宽高可省略，默认按原始尺寸适配版心）
- 无序/有序/嵌套列表（最多 9 级）、任务列表 `- [ ]` / `- [x]`
- GFM 管道表格（首行表头，支持 `:---` / `---:` / `:---:` 对齐）
- `> 引用`、` ``` ` 围栏代码块、`---` 分隔线
- `$$…$$` 块级公式、`$…$` 行内公式（LaTeX 子集：`\frac`、`\sqrt[n]{}`、`^`、`_`、`\sum`/`\int`/`\prod` 带上下限、希腊字母与常用运算符、`\left(…\right)`、`\begin{matrix|pmatrix|bmatrix|vmatrix|cases|aligned}`、`\text`、`\mathbf`、`\mathrm`、`\mathbb{R}` 等）
- 单独一行 `[TOC]` → 目录域（打开文档时 Word 会提示更新域；`docx_read` 显示为 `{{TOC …}}`）
- 单独一行 `\pagebreak`（或 `\newpage`、`<!-- pagebreak -->`）→ 分页
- `{{page}}` / `{{pages}}` → PAGE / NUMPAGES 域（适合正文与页眉页脚）

## `docx_edit` 操作（`ops` 数组）

所有 `index` 均为 `docx_read` 显示的 1 起始块序号（段落与表格合计）；省略或 `"end"` 表示追加到末尾。多个操作按顺序执行，后面的操作看到前面操作的结果。长度单位：`spacing` 的 before/after 为 pt、line 为倍数；`indent`、`margins`、图片宽高、列宽为 cm（数字）或带单位字符串（`"12pt"`、`"1in"`、`"10mm"`）。颜色为 `"RRGGBB"`。

| op | 参数 |
|---|---|
| `insert_markdown` | `{index?, markdown, style?}` |
| `insert_heading` | `{index?, level 1-6, text}`（text 支持行内 markdown） |
| `insert_paragraph` | `{index?, text \| markdown \| runs, style?, align?, spacing?, indent?, bold?, italic?, underline?, strike?, color?, size?, font?, highlight?, bullet?, numbered?}` |
| `update_paragraph` | `{index, text \| markdown \| runs?, style?, align?, spacing?, indent?, pageBreakBefore?, keepNext?, borderBottom?, shading?}` |
| `delete_block` | `{index, count?}` |
| `replace_text` | `{find \| regex, replace, matchCase? true, all? true, index?, occurrence?, trackChanges?, author?}`（regex 替换支持 `$1..$9`） |
| `format_text` | `{index?, find \| regex?, occurrence?, all?, formatting:{bold?,italic?,underline?,strike?,color?,size?,font?,highlight?,superscript?,subscript?,clear?}}`（省略 find/regex 作用于整段；布尔 `false` 显式取消格式） |
| `set_paragraph_style` | `{index, style?, align?, spacing?, indent?, pageBreakBefore?, keepNext?, keepLines?, borderBottom? \| null, shading? \| null}` |
| `insert_table` | `{index?, rows: string[][], header? true, style?, columnWidths?, alignments?, align?}` |
| `update_table_cell` | `{index (表格块), row (1 起始), col (1 起始), markdown \| text}` |
| `add_table_row` | `{index, values: string[], position?}`（position 为插入到该行之前；默认追加） |
| `delete_table_row` | `{index, row}`（删除最后一行会移除整张表） |
| `merge_table_cells` | `{index, row, col, rowSpan?, colSpan?}`（被合并单元格的内容追加到左上角单元格） |
| `insert_image` | `{index?, image, width?, height?, align?, alt?}` |
| `insert_page_break` | `{index?}` |
| `insert_section` | `{index, type? nextPage\|continuous\|evenPage\|oddPage, page?:{size?, orientation?, margins?}}`（从该块开始新节） |
| `set_page_setup` | `{section? "all"\|"last"\|n, size?, orientation?, margins?}`（默认 all） |
| `set_header` / `set_footer` | `{content, type? default\|first\|even, section? "all"\|"last"\|n}`（content 支持 markdown 与 `{{page}}`、`{{pages}}`；空字符串生成空白页眉/页脚） |
| `insert_toc` | `{index?, minLevel? 1, maxLevel? 3, placeholder?}`（同时开启打开时更新域） |
| `add_bookmark` | `{index, name, find? \| regex?}`（包裹匹配文本或整段） |
| `add_comment` | `{index, find? \| regex?, comment, author?, initials?}` |
| `add_footnote` | `{index, find? \| regex?, footnote}`（引用放在匹配文本之后或段末） |
| `insert_formula` | `{index?, latex? \| omml?, display? true}` |
| `set_watermark` | `{text, color?, opacity?, rotation?, fontSize?, font?, section?}`（写入所选节使用的默认页眉，保留原页眉内容） |

### 保真编辑说明

- 直接修改 `word/document.xml` 等 OOXML 部件，其余部件（媒体、主题、未知扩展）原样保留。
- `replace_text` / `format_text` 在可行时会拆分 run 以保留未匹配部分的格式；跨超链接等容器的替换会退化为逐 run 文本替换。`trackChanges: true` 对普通 run 生成标准 `w:ins` / `w:del`（带作者与时间）。
- 如某操作失败，整批操作都不会写入磁盘；错误信息包含操作序号与原因。

## 页面渲染（`docx_render_page`）

可插拔渲染链，`renderer: "auto"` 时按 `rendererOrder` 选择第一个可用后端；指定 `renderer` 时只用该后端（不可用会报错并给出原因）：

| 后端 | 平台 | 保真度 | 依赖 | 说明 |
|---|---|---|---|---|
| `word-com` | 仅 Windows | 最高（由 Word 导出 PDF 再栅格化为 PNG） | 已安装 Microsoft Word + PowerShell | 自动化打开只读副本、`ExportAsFixedFormat` 导出 PDF、不修改原文件 |
| `libreoffice` | Windows / Linux / macOS | 高 | 已安装 LibreOffice（`soffice`） | `soffice --headless --convert-to pdf`，独立临时用户配置目录，不干扰正在运行的 LibreOffice |
| `headless-html` | 全平台 | 中（近似版式） | npm 依赖内的 Chromium（`playwright-core`） | docx → HTML/CSS → Paged.js 分页 → 无头 Chromium 截图，每个节单独分页以支持不同纸张/方向/页眉页脚 |

- **浏览器来源**：`browserPath` 选项 / `DOCX_BROWSER_EXECUTABLE` / `HBT_EXECUTABLE` → 用户级 Playwright 浏览器缓存（`chromium_headless_shell-*` 优先，其次 `chromium-*`；与 `headless-browser-toolkit` skill 共用同一份缓存，不会重复下载）→ 系统 Chrome / Edge / Chromium。找不到浏览器时直接报错并提示 `npx playwright install chromium --only-shell`（不会自动下载）。
- `headless-html` 局限：复杂元素（文本框、浮动图形、艺术字、图表、水印）不绘制或为近似；目录显示为占位文本；公式显示为线性文本；页眉页脚渲染为文本、页码域正确；字体依赖系统已装字体（Linux/WSL 需装中文字体）。
- 页面图以 `{type:"file", mime:"image/png", uri:"data:image/png;base64,…"}` 形式随工具结果返回；模型需具备视觉输入能力才能“看到”图片，图片同时保存在磁盘供人工查看。
- **为什么 `docx_render_page` 是直接工具**：OpenCode V2 中，在 Code Mode `execute` 里调用工具时只会把文本结果回传给模型，图片附件不会被转发；因此该工具以 `codemode: false` 注册为直接工具，其 `content` 中的图片文件块会作为附件进入模型上下文。若当前客户端/模型仍未展示图片，工具文本摘要会提示模型对 `saved` 中的 PNG 路径调用内置 `read` 工具（`read` 会把图片传给模型）。
- 每次渲染后若文档被修改，下一次渲染会基于最新文件重新计算分页。

## 配置项

| 选项 | 说明 |
|---|---|
| `sofficePath` | LibreOffice 可执行文件路径（也读环境变量 `DOCX_SOFFICE_PATH`）。 |
| `browserPath` | Chromium/Chrome/Edge 可执行文件路径（也读 `DOCX_BROWSER_EXECUTABLE` / `HBT_EXECUTABLE`）。 |
| `rendererOrder` | `docx_render_page` 自动模式的后端顺序，默认 `["word-com","libreoffice","headless-html"]`。 |
| `pdfRendererOrder` | `docx_export_pdf` 自动模式的后端顺序，默认 `["word-com","libreoffice"]`。 |
| `disableWordCom` | 设为 `true` 跳过 Windows Word COM 探测。 |
| `timeoutMs` | 外部转换超时（毫秒），默认由后端决定（120–180 秒）。 |

## 限制

- 旧版二进制 `.doc` 只能读取文本，不能编辑/创建/渲染；页面渲染 `.doc` 需要 LibreOffice 或 Word（它们可直接读 `.doc`）。
- `docx_export_pdf` 无纯 JS 回退，必须安装 Microsoft Word（Windows）或 LibreOffice。
- 页眉页脚、批注、脚注、修订等通过 OOXML 直接写入；建议在 Word/WPS 中打开一次确认最终效果，并用 `docx_render_page` 做版式自检（`word-com`/`libreoffice` 后端最贴近真实排版）。
- `[TOC]` 目录域需要 Word/WPS 更新域后才有条目（`headless-html` 预览中显示占位文本）。
- 公式支持 LaTeX 常用子集；复杂公式可直接传 `omml` 原始 XML（`insert_formula`）。

## 开发与测试

```bash
npm install
npm test        # node --test test/  （29 项：核心/工具/渲染）
npm run build   # esbuild 打包 src/plugin.js → dist/index.js（外部依赖不打包）
```

渲染相关测试需要本机有 Playwright 缓存的 Chromium（没有时自动跳过）；`.doc` 真实文件测试在找不到 `.doc` 样例时自动跳过。

`docx_render_page` 依赖的独立 npm 包：`playwright-core`、`pagedjs`、`pdfjs-dist`、`@napi-rs/canvas`；`.doc` 读取使用 `word-extractor`；OOXML 处理使用 `jszip` 与 `@xmldom/xmldom`。
