# 计划、执行与交付契约

## 命令

入口为 `python -B <skill>/scripts/run.py [--input I --work W --out O] 子命令`。三个目录默认分别为 `/input`、`/app/work` 和 `/app/output`，应互不嵌套。每个案例使用独立的 W、O，不混放其他工作。支持空格和中文路径，调用时加引号。所有 JSON 使用 UTF-8，路径按实际大小写，输入文件名相对 I，用正斜线。保留原件，不写入技能目录。

| 子命令 | 用途和副作用 |
|---|---|
| `scan` | 索引真实文件、列出每份 PPTX/POTX 的页和版式。生成 W/requirements.json 等清单，不建稿。|
| `auto` | 从真实输入生成 W/plan.auto.json，先保存可编辑稿再尝试渲染。可选 `--draft` 或 `--pdf PATH`，不可同时指定。|
| `build PLAN` | 从原件构建，尝试自动导出和检查。PLAN 是工作区计划文件的路径。每次构建重新读取原件与权限。|
| `build PLAN --draft` | 先保存 PPTX、说明和检查结果，跳过真实导出。随后运行无此选项的构建。|
| `build PLAN --pdf PATH` | 仅在另一个真实 Office 渲染器已从**本次相同计划、相同输入和相同脚本**生成 PDF 时使用。核对源稿哈希和每页。不得传论文、旧稿或拟制 PDF。|
| `finish REVIEW` | 对照当前版本和哈希收录逐页复核，刷新状态。不会代替实际看图。|

## 自动规划和手工修订

自动读取实际工作单、case.json 与 task.md。W/requirements.json 包含字段来源、明确冲突、硬约束与原始任务行。发现模式、页数、输入文件、固定页序不一致时，回到原件检查。缺模板或缺材料不能使用演示练习代替。原文出现冗余文件名时核实它描述的是输入还是交付。工作单的常见字段如下。

| 用途 | 例子 |
|---|---|
| 任务 | mode、slide_count、duration_seconds、audience、language、fixed_order（按放映位置的角色数组）。target_template、starting_deck 相对 I。|
| 目标 | output_pptx、output_pdf 或 output_contract 中的路径描述符。文件名冲突需先解决。|
| 可改范围 | locked_slides、allowed_slides、allowed_objects、preserve_objects、allow_notes，目标用原稿 slide 与 id，加可选 cell 或改为 notes。显式 edits 中的 find 和 text 按顺序核验。|
| 迁移 | slides 列表中的 source_slide、role、layout、material_id。原稿需合并时手工在页上说明 merged_from 和 why，明确记录未选用的页及原因。|
| 研究内容 | material.json 中的 slides 或其他结构化材料，推荐每条含 role、claim、body、notes、citation，可带 table（二维字符串数组）、image（输入相对路径）、caption 及 evidence。真实材料结构不同，使用自动提取的索引完成逐段核准。|

页码和表格行列从 1 开始，JSON 数组索引从 0 开始。仅有自然语言授权且没有结构化可改范围时，可在计划中增加 `"edit_scope":[{"slide":2,"id":3,"cell":[3,2],"quote":"Correct the transcription error for sample B on slide 2"}]`。引用必须逐字出现在 task.md 的肯定编辑指令中，逐项核准语义和实际目标。这不能解锁锁定页或扩大结构化权限。文本范围无法明确时保留原稿，列为未满足。未经明确授权不删页、换序或新增对象。

按角色和指定材料 ID 匹配候选内容。文本只有零散片段时不能将首批摘句视为全文提炼。先核准研究主线，再改计划。已有结构化材料仍要对照原论文。候选引文标记 candidate，原稿定位标记 origin_only，两者均不单独充当研究事实证据。生成页对仅保留旧 4:3 默认占位宽度的宽屏模板尝试拓宽标题与内容，母版不改。需要固定几何时，在手工计划中使用原版式槽位并省略 box。

## 计划格式

查看 [完整的两页局部编辑示例](../example/plan.json)。以下为另一种**示例片段**，用合成材料展示按版式建页。实际任务应改用当前材料和真实版式，按原文补足关键数字绑定。

```json
{
  "mode":"generate", "base":"template.pptx",
  "count":1, "seconds":35, "audience":"Lab group", "language":"English",
  "pages":[{
    "layout":6, "role":"Observed result", "seconds":35,
    "claim":"Sample B measured 6.01 mg/L of nitrate",
    "why":"Show the two observations without generalizing.",
    "ops":[
      {"ph":0,"text":"Sample B measured 6.01 mg/L of nitrate","size":28},
      {"kind":"table","name":"Readings","box":[0.8,1.9,8.4,2.6],
       "rows":[["Sample","Nitrate (mg/L)"],["A","4.20"],["B","6.01"]]},
      {"name":"Scope","text":"One reading per sample limits the comparison to this pair.","box":[0.8,4.8,8.4,0.9],"size":18},
      {"name":"Source","text":"Synthetic example · readings.csv and study.txt","box":[0.8,6,8.4,0.5],"size":14}
    ],
    "notes":"Sample A measured 4.20 mg/L and sample B measured 6.01 mg/L. We have one reading for each sample, so the comparison ends here.",
    "evidence":[
      {"file":"readings.csv","unit":"L1","quote":"sample,nitrate_mg_L","supports":"Analyte and units"},
      {"file":"readings.csv","unit":"L2","quote":"A,4.20","supports":"A reading"},
      {"file":"readings.csv","unit":"L3","quote":"B,6.01","supports":"B reading",
       "bindings":[{"id":2,"value":"6.01"},{"id":3,"cell":[3,2],"value":"6.01"},{"notes":true,"value":"6.01"}]},
      {"file":"study.txt","unit":"L2","quote":"One reading per sample limits the comparison to this pair.","supports":"Scope"}
    ]
  }],
  "fields":{}, "uncertainty":[], "unmet":[]
}
```

### 全稿与页序

- `mode` 取 `edit`（base 是起始稿）、`generate`（base 是模板）或 `adapt`（base 是目标模板，另有 `start` 指向起始稿）。使用真实的、无宏的 Transitional PPTX 或 POTX。保存格式为 PPTX。模板中的示例页仅在 edit 模式显式选取时保留。保留样页上自定义页脚或固定位置图形时注意这一点。
- `count` 是任务要求的总页数，`seconds` 是计划总秒数，`audience` 与 `language` 按任务填写。无内置页数上限。按任务决定封面和附页是否计时。不计时的附页填 0 秒并说明理由。未指定时据实说明采用的假设。算法仅自动比对案例常用顶层字段，需自行核对文字要求和嵌套约束。页数和画布按放映页树与 sldSz 复核，原稿的扩展属性缓存可能过时。
- `pages` 按最终放映顺序列出所有页。每页包含 `role`、`claim`、`seconds`、`evidence`，新建或有改动时还要写 `why`、`ops` 和需要的 `notes`。claim 用于证据映射，真正可见的主张须写进页面。notes 为真实演讲备注全文，省略时原页备注保留。若只更正备注中的一处数字，先读原文，仅改该处再写回，整段写回会统一采用首段和首文字片段样式。
- 编辑原页用 `source` 指定原放映页码，从 1 开始且不可重复。锁定页写 `"keep":true`，不要写操作或备注。新插页只写 `layout`。删页必须由任务允许，在全稿 `drop` 中显式列出被省略的原页号。包含节、自定义放映或指向被删除页的内部链接时，保序就地改或用专业工具同步修复这些关系。
- 建页使用 `layout`，它是 `decks.json` 对应稿件 `layouts` 数组的**第几项（从 1 开始）**，不能靠 XML 文件名推算。adapt 每页另填原稿的 `source`，用于比较；按原稿与原论文逐项编写目标 ops 与 notes。图像可用 media 提取，原生表格可读 cells 后填写 rows。不会自动跨母版搬运图表工作簿、动画或组合形状。
- `uncertainty` 列研究本身的不确定性、合理假设，`unmet` 列影响完成度的缺件、无法判断或失败，后者会保持 partial。两者均为数组。遇到缺章、缺图或无法核实的数值，写清位置、影响和已采取措施。

### 页面对象

`ops` 顺序执行。形状 `id` 取当前页 shapes 的数值 ID，`ph` 是真实占位符的 idx（常见标题为 0）。二选一，必须唯一。新页先用 ph 继承已有槽位。版式中指定槽位不存在时换合适版式，任务允许时才用自定义框。`box` 是左上原点的 [左,上,宽,高]，单位英寸。按实际画布、母版留白及页脚安全区设置。新建对象 ID 可在草稿的 `structure.json` 回读。

| 操作 | 参数与限制 |
|---|---|
| 原位文本 | `{"id":4,"find":"0.91","text":"0.19"}`。只允许一次命中，可跨同一段落的相邻 run，保留其他文本格式。不要跨换行、公式或域匹配。修改表格加 `"cell":[行,列]`，均从 1 开始，包括表头。|
| 填槽或整段改写 | `{"ph":1,"text":"第一段\n第二段"}`。不写 find 时替换该文本体，沿用首段、首 run 样式。混合格式、链接或复杂符号优先用 find。新增独立文本给 box 和 text，省略 id、ph。可选 size（磅）、bold（布尔）、color（六位 RGB）、name。固定模板优先继承样式。|
| 原生表格 | `kind:"table"`，指定 box 或 ph，给矩形字符串数组 rows，含单位和表头。可设 widths 正权重、size（默认 17 磅）、style（现有表格样式 GUID）。不得用浮点数转写原始显示精度。|
| 原图 | `{"kind":"image","crop":"fig.png","box":[0.7,1.6,7,4.5],"name":"Fig 3b","alt":"…"}`。crop 相对 W，来自 crop 或 media 命令，保留同名 .json 侧车。直接插独立原图则以 `"file":"images/fig.png"` 代替 crop，相对 I。支持 PNG 与常规 JPEG，保持宽高比居中。图注与来源另用可编辑文本，alt 不能替代可见图注。|
| 替换图或整表 | 仅在授权重建时带原 id 或 ph，另加 `"replace":true`；没给 box 时复用可测量槽位。保留原形状 ID 和层次，原对象上的动画、链接、特效或裁切需单独复核。|

### 证据与检查

每页至少一个 evidence 对象。写 file、unit、quote（原句或带列关系的连续短原文）、supports（支持的可见内容和上下文）。可增加 section、figure、panel、printed_page、derivation 等定位。原图用 `visual` 写实际观察到的区域和标签，允许没有 quote。图片文件 unit 为 image，PDF 裁图用 pN，嵌入图用原部件名。图像来源、裁框和文件哈希会与保存稿逐页核对。证据键见 [原件定位](sources.md)。

`bindings` 为可选的精确核对数组。每项给 value 字符串和 id（可带 cell）或 `"notes":true`，核实指定文字同时出现在该条 quote 和实际保存的目标中。不要用视觉推断值或推导值冒充逐字引文。单位单列、数值与组别对应、适用条件、正负号、比例和科学含义仍需对原文检查。脚本也列出未在引文中出现的数字，页码、年份、图号、千位分隔、换算和公式都可能需要人工解释。

`audit.json` 中 errors 是未解决的问题，checks 是疑点。检查 PPTX 和对应实际渲染，修正错误后重新 build。检查表单见 W/review-form.json，保存副本为 W/review.json。保留 version 与两个哈希。逐页填写 source_check（核对位置及结果）、visual_check（所见排版）、delivery_check（讲述、约束与原件保留）、ok（布尔值）。checks_explained 记录逐项判断。真实未解决事项填入 unresolved 数组。不能用表单抹去渲染失败或证据错误。

### 动态输出字段与版本

- 默认根字段和文件见 [README](../README.md)。工作单、计划和契约中的输出文件名需一致，可含相对子目录。计划的 `deck_name` 与 `pdf_name` 可在未指定时改名。`fields` 提供本案额外值，脚本生成的实际状态、证据和路径优先。原 `output_contract` 优先于 `contract_keys`。
- 支持字段数组、required 与 required_files、常用 properties、嵌套对象与数组、path 描述符及枚举。例为 `{"type":"path","required":true,"value":"docs/talk.pptx"}`。文件写入、复开和校验后回填相对路径。需补充本案说明文件时，先在 W 实际生成，计划设 `"extra_files":{"summary.json":"analysis/summary.json"}`，键为 O 下交付路径，值为 W 下来源路径，不能覆盖自动产物。保留实际 JSON 类型和原始标识。无法推断的必填字段将留空并报告，复核前补充真实值。脚本不支持所有 JSON Schema 关键字。
- W/versions/vNNN 保存版本，O 保持最近已构建快照。history.json 列出阶段、哈希、变动页和运行时间，changes.json 的 since_previous 按放映位置比较。换序与合并须结合原页对应。回退时从旧计划和相同原件重建并重新复核。重建失败时先看 W/last-failure.json 和 W/latest.json，原快照可能仍然存在。不要手改受管输出。
- 未实际计时，actual_seconds 留 null。只有实测时才在复核每页填 actual_seconds，估算单列。complete 要求所有已识别要求、导出、内容核对与逐页复核通过。partial 表示仍有缺项，blocked 表示无法安全构建，契约有特定枚举时随契约映射。退出码 0 也可能为 partial。图中文字提取顺序误报应保留原始检查，并注明 PNG 具体位置及核准值。
