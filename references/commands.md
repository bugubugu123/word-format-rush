# 操作速查

选择装有 python-docx 和 lxml 的 Python 3.10 或更新解释器。PowerShell 示例中 `$py` 是该解释器的绝对路径，`$s` 是本技能的 scripts 目录，`$src`、`$tpl` 是本次目标稿和模板的完整路径。用 `-LiteralPath` 处理中文、空格和方括号。每条命令失败后先检查错误，勿沿用旧输出。脚本和本技能无须放进项目文件夹。

## 先检查当前安装

在首次打开稿件前检查版本。下方 `$py` 指向装有依赖的 Python。用户要求升级或恢复时参照[更新与恢复](update-policy.md)。同一文稿任务中只向用户展示一次重复的版本警告。检查结果和进程退出码均须核对。

```powershell
$check = & $py -I -B -X utf8 "$s/check_update.py" --task | ConvertFrom-Json
if ($LASTEXITCODE -ne 0 -or !$check.continue_task) {
    throw ($check.notice ?? $check.error ?? '未能确认安装目录状态')
}
```

直接运行文档命令时，会在读写用户文件前再次核对状态。退出码 3 是文档复核，4 是安装占用或待恢复，5 是已确认必须更新。辅助命令的提醒写入标准错误，不混入路径和报告。

## A. 隔离和识别

```powershell
$env:PYTHONUTF8 = '1'
$env:PYTHONDONTWRITEBYTECODE = '1'
$job = & $py "$s/handoff.py" start $src --template $tpl
if ($LASTEXITCODE -ne 0) { throw '输入快照失败' }
```

无模板时省略 `--template $tpl`。默认在源稿旁的 `.work/word-日期-随机值/` 生成 `source.原扩展名`、可选 `template.原扩展名` 和 `inputs.json`。目录只读、同步中或路径太长时用 `--work 本地可写根目录`。不要改快照或清单。只检查一个 DOCX 时也可直接只读审计。

```powershell
& $py "$s/audit.py" "$job/source.docx" --json "$job/before.json" --media "$job/images"
& $py "$s/layout.py" scan "$job/template.docx" --json "$job/styles.json"
& $py "$s/layout.py" scan "$job/source.docx" --json "$job/target.json"
```

- 按需省略媒体和 JSON。二者均拒绝覆盖。旧 DOC 先按 C 转出工作 DOCX，并将命令中的输入换为实际路径。
- **两套位置不能互用**。`audit.py` 的 `part,p` 为各部件从 1 起的 XML 段落序号，计表内及文本框。图片的 `index` 是引用顺序，`rid` 仅在其部件内唯一。浮动对象的锚点与视觉位置可能不同。`layout.py` 的 `index` 从 0 起，对应 `Document.paragraphs`，不计表内与文本框。按文字、上下文、部件及对象共同定位。
- `audit.py` 的 `captions/continuations/review/warnings` 分别给主标题、续题、待判断段落和异常。`fields` 可对照域代码与缓存，`images` 含上下文及域结果归属。没报错仍需查正文里的手写引用、无编号或罕见题注、图表目录、修订与批注。
- `yellow[].marked_text` 是直接高亮或黄底的文字摘要。底纹、样式继承色及非文字标记需要看预览。`no_adjacent_table_or_image` 提醒检查题名附近有无表体，`check_figure_alt_text` 提醒图片替代文字可能仍用旧号。两者都按常见相邻位置推断，浮图、表前说明、同段多图或跨页时以实际内容为准。
- `scan` 的 `numbering[numId][ilvl]` 列出常见多级列表的编号格式、占位符、重启覆盖和缩进，可由 `formats[].list` 查找。没有编号定义的手打序号需要从正文样本识别；间接样式链接、图片项目符号和复杂自定义编号须复核。
- `scan` 报告的 `paragraphs[].format` 对应 `formats` 的下标。按样式继承和代表文字推算，单位沿用 OOXML。字号为半磅，段前后和固定行距通常为 1/20 磅，自动行距以 240 为单倍，字符缩进为 1/100 字符。区分主题字体和显式字体。混合格式、主题和网格最终看渲染。

## B. 从归纳到套版

常规任务先走 [格式归纳](formatting.md)，同时分析模板和待改稿，生成可复核的规则和位置计划。只有明确样本及指定范围，或只需选定段落、单节边距时才用下面的显式入口。

下列数字仅说明命令形式。由助手根据 A 的两份报告选择实际样本和范围，用户无需给出段落序号。

```powershell
& $py "$s/layout.py" apply "$job/template.docx" "$job/source.docx" "$job/styled.docx" --rule 'body:8=6-9,12,15-20' --rule 'h1:4=5' --rule 'h2:6=10' --rule 'h3:7=11' --levels 'chineseCounting=%1、|chineseCounting=（%2）|decimal=%3、' --page
```

- 规则为 `角色:模板段=目标段或闭区间`。每角色一条，目标不能重叠。可用 `body h1 h2 h3 fig tab note part item`。脚本只改指定顶层段落，创建“套版·…”段落样式，保留表格、段落文字、行内特殊对象和大部分强调。它不负责整页封面、题注增删或自动判定标题语义。空段、纯对象段、目录和受保护区域不纳入映射。新一轮自动复用可兼容的独立样式。若规则有变化，生成不影响其他段落的独立样式。
- `--page` 仅限单节，复制纸张方向、尺寸、页边距和页眉页脚距离。省略则保留目标稿设置。模板内容、页眉文本、文档网格和主题不会自动复制。
- `--levels` 仅用于已经核对且无手打编号的标题，连续指定从一级开始的各级格式。允许 `decimal`、`chineseCounting` 等及 `%1.%2` 形式。它创建独立的自动编号系列。若依赖模板的特殊制表位、悬挂缩进、分章重启或内置标题样式，应专门移植编号定义和样式关联。省略此参数时保留原段落编号。已有编号不要叠加。
- 公式、表格、截图和图号处理见 [内容处理](content.md)。改动了段落结构后重做定位。禁止把旧版本的数字下标用于新版本。

## C. Word 转换、刷新、预览

限可信本地文档。Windows、PowerShell 7 及以上和已安装的 Microsoft Word。使用本地盘符绝对路径，目标文件必须尚不存在。下面各行是独立用法，按需选择。

```powershell
& "$s/word.ps1" -Python $py -Source "$job/template.doc" -Output "$job/ref.docx" -Pdf "$job/ref.pdf"
& "$s/word.ps1" -Python $py -Source "$job/source.docx" -Pdf "$job/before.pdf"
& "$s/word.ps1" -Python $py -Source "$job/styled.docx" -Output "$job/ready.docx" -Refresh -Pdf "$job/after.pdf"
& "$s/word.ps1" -Python $py -Source "$job/source.docx" -Output "$job/ready.doc" -Pdf "$job/converted.pdf"
& $py "$s/proof.py" "$job/converted.pdf" "$job/proof" --before "$job/before.pdf"
```

- 仅转格式默认不带 `-Refresh`。内部域有变动时才加，并给新输出。脚本用隐藏的独立实例，关闭宏和自动链接更新，打开副本，两轮更新允许的内部域，重开输出后统计并导出。跳过的锁定域、嵌套域、外链和引文插件域要逐类核查，不代表成功刷新。用 Word 处理时串行运行。
- `proof.py` 优先用 pypdfium2，缺少时尝试 PyMuPDF。配合 Pillow 输出逐页 PNG、差异图和 `report.json`。可选 `--dpi 144`。只需渲染时省略 `--before`。像素差异是定位线索，忽略空白的文本比较不能判断公式编辑性、字距或遗漏的图片。与源稿分页本就不同的排版任务，按章节和内容对应复核。
- 重新对最终 DOCX 调用 A 的审计，与原始清单比对。DOC 以 Word 重开后的数据和实际版面为准。正式交付前按 D 将真实 DOC 回转成工作 DOCX 辅查，说明回转存在误差。

## D. 校核和交付

按 [校核说明](verification.md) 选择对应的命令。已用归纳计划处理 DOCX 时，套版步骤加 `--plan`。显式映射另用实际样本与 Word 预览核查版面。第一条核对按计划生成的 DOCX，后两条配合完成 DOC 回转核验。

```powershell
& $py "$s/verify.py" "$job/source.docx" "$job/ready.docx" --plan "$job/plan.json" --report "$job/qa.json"
& "$s/word.ps1" -Python $py -Source "$job/ready.doc" -Output "$job/readback.docx" -Receipt "$job/readback.json"
& $py "$s/verify.py" "$job/source.docx" "$job/ready.doc" --candidate-receipt "$job/readback.json" --report "$job/old-qa.json"
```

校核退出成功且已完成版面核实后才交付。核验过的候选文件放在 `$job` 根目录，用不同于 source、template 的文件名。以下二选一。

```powershell
& $py "$s/handoff.py" deliver $job "$job/ready.doc" --report "$job/old-qa.json" --new $newPath
& $py "$s/handoff.py" deliver $job "$job/ready.docx" --report "$job/qa.json" --replace $src
```

`--new` 只创建不存在的目标。`--replace` 仅用于用户要求的同格式原位更新，必须给出准确原稿路径。两者都会校验输入及快照摘要、候选包与后缀和落盘字节。锁文件检查是辅助措施，无法识别所有未保存编辑。发生冲突时保留副本、对照最新稿重做受影响部分，勿删锁或修改清单。需恢复时先确认用户要求及交付后有无新修改，再将对应快照作为新一轮的候选。
