# 专用引擎调用说明

在 Skill 根目录执行 `bin\DocxMathTypeEngine.exe --describe --json`，确认 `Headless=true` 和所需 `Actions`。常规调用直接使用 `--request -` 从标准输入读一个 UTF-8 JSON 对象，也可使用 `--request "请求文件路径"` 读取 UTF-8 文件。引擎不依赖 PowerShell、Python、桌面版程序或注册表中的程序路径。

## 传入请求

以下示例使用 PowerShell 7 生成 JSON，对中文、空格和反斜杠自动转义。Windows PowerShell 5.1 请用 UTF-8 请求文件，或使用保留的 `scripts/scan.ps1`、`scripts/convert.ps1` 入口。`scripts/connect.ps1` 仅检查包内引擎。

```powershell
$engine = (Resolve-Path -LiteralPath '.\bin\DocxMathTypeEngine.exe').Path
$folder = Join-Path $HOME 'Documents\论文'
$doc = (Join-Path $folder '原件.docx')
function Invoke-EquationRequest($request) {
    $events = $request | ConvertTo-Json -Depth 8 -Compress | & $engine --request -
    $events | ForEach-Object { $_ | ConvertFrom-Json } | Where-Object Event -ne 'STARTED'
}
```

除 `query`、`batch` 外均使用 `input`。改写文档时必须指定 `output`，父目录须已存在，文件须为同扩展名的新路径。可指定尚不存在的 `task_dir`。默认工作目录为 `%LOCALAPPDATA%\DocxMathTypeBatch\agent-tasks` 下的独立子目录。`timeout` 表示没有进展的最长秒数，默认 120，范围 5–3600。

## 智能分章与独立修号

```powershell
# 一次完成转换、按章重排、刷新已有正文 REF 引用。行内公式不加号。
$smart = @{mode='smart'; format='(#C1-#E1)'; link_text_references=$true}
$result = Invoke-EquationRequest @{action='convert'; input=$doc; output=(Join-Path $folder '终稿.docx'); numbering=$smart}
$result.Numbering

# 只读预演。只查现有编号时省略 numbering，按已有章节标记处理。
$preview = Invoke-EquationRequest @{action='audit'; input=$doc}
Invoke-EquationRequest @{action='query'; report=$preview.ReportPath; list='numbers'; problems_only=$true}

# 用户要求修复时沿用预演使用的输入和编号选项，不传转换参数。
Invoke-EquationRequest @{action='number'; input=$doc; output=(Join-Path $folder '修复编号.docx')}
```

| `numbering.mode` | 作用 |
| --- | --- |
| `smart` | 根据标题、大纲、列表及上下文识别章节，整理章节标记并重排右编号。按章默认 `(#C1-#E1)`，按章节可用 `(#C1.#S1-#E1)` |
| `rebuild` | 使用已有章节标记。`audit` 和 `number` 默认采用此模式，默认格式 `(#C1-#E1)`。需要连续编号时显式给 `format='(#E1)'` |
| `manual` | 仅用于正向转换时指定起点，如 `@{mode='manual';format='(#C1-#E1)';chapter=3;start=5}`。章、节、起点分别用 `chapter`、`section`、`start` |

`convert` 省略 `numbering` 时只转换。`smart` 和 `rebuild` 对整个正文的独立 MathType 公式生效，包括原来就有的公式。只处理编号不转换 LaTeX 或 OMML。没有可用章节标记时，章号可能默认从 1 起步，见 `DefaultStarts`。请核对 `RecognizedHeadings`、`UnresolvedHeadings`、`UnmappedBookmarks` 和 `NoMatchingHeadings`，不要把默认章号描述为识别成功。章节标题不明确时可先用同选项的 `audit` 评估已有 MathType 对象。

报告 `Numbering.Items` 逐条给出正文段落序号、`Before`、`After`。`MISSING` 表示漏号，`RENUMBER` 表示原编号不同，`MANUAL` 表示手打公式号，`UNCHANGED` 表示显示值相同，`UNREADABLE` 表示旧值无法可靠读取，`SKIPPED` 含跳过原因 `Reason`。`References` 是处理的关联引用数。默认只更新已关联书签的正文 REF 域。

若用户要求一并更新手打的正文公式引用，在 `smart` 或 `rebuild` 中显式设置 `link_text_references=true`。使用标准模式。程序只把“式(2.12)”这类有明确前缀、旧号唯一且编号文本未被拆开的引用改为 Word REF 域，保留字体并共用目标书签。普通括号数字、图表引用和已有域保持原样。含复杂域、书签、内容控件或修订的段落不自动改写。检查 `TextReferencesLinked` 和 `UnresolvedTextReferences`。后者统计识别到但找不到唯一目标的引用，不能据此保证所有写法都被识别。

`audit` 只预演，无输出文档。

## 只转换指定公式

```powershell
# 只筛第三章的候选。省略 chapter 可跨章查询，contains 取原文子串，duplicates 查重复原文。
$scan = Invoke-EquationRequest @{action='scan'; input=$doc}
$page = Invoke-EquationRequest @{action='query'; report=$scan.ReportPath; chapter=3; limit=20}
$page.Items | Select-Object Id,Chapter,Paragraph,Status,Before,Source,After
# 按用户要求选定本次清单中的 Id。以下 4 和 7 仅为示例。
Invoke-EquationRequest @{
    action='convert'; input=$doc; output=(Join-Path $folder '选定公式.docx')
    scan_report=$scan.ReportPath; ids=@(4,7)
}
```

核对 `Matched` 和 `Returned`，用 `offset` 翻页，`limit` 默认 20、上限 100。章号不明确的候选计入 `Unassigned`，检查其上下文。仅可选择 `Status=READY`、`Region=BODY` 的正文条目。精选转换限正向标准模式，不能叠加全篇编号、区域、行距、跳过 OMML 或部分范围。引擎复核输入路径、原文件哈希、Word 位置和原文。文件变动或重试部分失败项时，对当前副本重新扫描并按内容与上下文匹配，禁止沿用旧编号直接重试。

`query` 始终传 `report`。`list` 可取 `items`、`numbers`、`issues`、`warnings`。筛选可用 `ids`、`contains`、`paragraph_from`、`paragraph_to`、`problems_only`、`duplicates`。`chapter` 只用于扫描清单。重复按整份报告的相同原文或相同旧编号判断。扫描段落按 Word 主文档计，编号段落按正文直接子段落计，均从 1 开始。转换加编号的转换位置属于编号前的文档。

## 转换参数与批量操作

| 参数 | 说明 |
| --- | --- |
| `mode` | 默认 `standard`，使用 Word 核验。仅明确要求时使用 `fast`、`ultra`，二者缺少标准核验 |
| `scope` | `all`、`inline`、`display`，默认正文全部。智能分章和重建编号要求 `all` |
| `regions` | 额外实验位置数组，可选 `tables`、`textboxes`、`headers`、`notes`。正文编号不会扩展至这些位置 |
| `font_size`、`skip_omml` | 正向默认跟随段落字号并转换 Word 公式，按需指定 1–256 磅或跳过 OMML |
| `inline_spacing`、`display_spacing` | 正向行距，可用 `follow`、`single`、`onehalf`、`double`、`exact:20`、`atleast:18`、`multiple:1.2` |
| `delimiter`、`keep_numbers` | 反向 `reverse` 使用 `bracket` 或 `dollar`，加 `keep_numbers=true` 保留右编号 |

转换时，单独传入 `"numbering":{"enabled":false}` 与省略 `numbering` 等效。空的 `regions` 数组和 `follow` 行距也按默认值处理。只转换行内公式时不设置行外行距或右编号，只转换行外公式时不设置行内行距。手动指定非默认章号或节号时，格式中应包含对应的 `#C` 或 `#S` 标记。选项冲突时，先看 `INVALID_OPTIONS` 事件的 `Reason`。

极速仅用 `scope=all`，不选额外区域、行距或跳过 OMML。正向极速必须传 `font_size`。手动编号限默认格式和起点。默认标准模式优先。

```powershell
# 多份文档顺序处理，各自有独立报告。审查和修复需按条件执行时先单独读取审查结果。
Invoke-EquationRequest @{action='batch'; jobs=@(
    @{action='reverse'; input=$doc; output=(Join-Path $folder '导出.docx'); keep_numbers=$true},
    @{action='audit'; input=(Join-Path $folder '附录.docx')}
)}
```

## 状态、隐私和中止

标准输出每行一个 JSON 事件。`STARTED` 提供 `StopFile`、`LogPath` 和 `ReportPath`。需中止时在对应 `StopFile` 路径新建空文件，等候 `FINISHED`，不要结束其他 Word 或 MathType 进程。脚本示例过滤了启动行，实时监控时直接读取原始输出。

检查 `COMPLETE`、`PARTIAL`、`SCANNED`、`QUERIED`、`FAILED` 或 `CANCELLED`。批量按 `Job` 区分任务，最后读取 `BATCH_FINISHED`。普通单项错误继续，取消或需恢复设置时停止后续任务。任务被占用时等前一任务结束。失败时结合 `ErrorCode`、`Reason` 和日志定位。部分完成也可能退出码为 0。

标准转换的 `WordReopenVerified` 对应转换核验。`VerificationScope=CONVERSION_THEN_NUMBERING_ASSETS` 表示转换后另核对编号前后的公式、附件和图片。完整报告可能包含正文和公式，默认只向用户展示计数、必要的问题片段和路径。
