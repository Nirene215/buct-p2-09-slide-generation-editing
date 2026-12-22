# 计划、执行与交付契约

## 命令

入口为 `python -B <skill>/scripts/run.py [--input I --work W --out O] 子命令`。三个目录默认分别为 `/input`、`/app/work` 和 `/app/output`，应互不嵌套。每个案例使用独立的 W、O，不混放其他工作。支持空格和中文路径，调用时加引号。所有 JSON 使用 UTF-8，路径按实际大小写，输入文件名相对 I，用正斜线。保留原件，不写入技能目录。

| 子命令 | 用途和副作用 |
|---|---|
| `scan` | 索引真实文件、列出每份 PPTX/POTX 的页和版式。首次写入带案例标识和待完成状态的 result.json。实际任务与资源清单由 Agent 阅读。|
| `build PLAN` | 从原件构建，尝试自动导出和检查。PLAN 是工作区计划文件的路径。首次构建没有索引时自动扫描，材料变化后重做 scan。|
| `build PLAN --draft` | 先保存 PPTX、说明和检查结果，跳过真实导出。随后运行无此选项的构建。|
| `build PLAN --pdf PATH` | 仅在另一个真实 Office 渲染器已从**本次相同计划、相同输入和相同脚本**生成 PDF 时使用。核对源稿哈希和每页。不得传论文、旧稿或拟制 PDF。|
| `finish REVIEW` | 对照当前版本和哈希收录逐页复核，刷新状态。不会代替实际看图。|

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

### 版本管理与交付

`scan → build → finish` 保留原有接口。每次 build 从原件重建，工作目录 W 的 `versions/vNNN` 保存版本。`latest.json` 记录最近一次成功构建的版本，O 中的 `history.json` 保留构建与复核的 UTC、哈希和变动页。`audit.json`、`structure.json` 与 `evidence.json` 分别是生成阶段的检查、对象清单和证据。生成阶段的 `ok`、`partial`、`failed` 和未填字段写在历史里。失败后查 W 的 `last-failure.json`，确认是否仍在查看旧稿。回退时取旧计划、原件和裁图重建，重新导出及复核。

完成复核后运行 `python -B scripts/contract_map.py --input I --work W --out O`。在平台使用与 run.py 相同的默认目录。只有草稿或导出失败时也执行，缺真实 PDF 时跳过 finish。适配器回读 PPTX、输出清单和真实记录。它可复制原件到约定别名，保留输入、原稿、原生输出和 PDF 字节。映射前的结果与差异文件留在 W 的 `before-mapping`。适配器同步本轮快照和文件校验清单，便于下轮重建清理上一轮的别名。不要手动覆盖已登记文件。目录混用、同名文件冲突或输出被改动时，保留现场，在新的 W、O 重跑。

#### 如何读工作单

读 I 下的 `case.json`、`task.md`、`material.json` 和实际的 `artifacts/slide-workorder.json`。同时检查工作单指向的论文、模板、底稿及限制。任务文字、未识别字段、自由文本和复杂嵌套条件由 Agent 逐条核实，待查项写到 `unmet` 或复核的 `unresolved`。检查器按案例和工作单分别核对 mode、slide_count、duration_seconds、language、audience、starting_deck 和 target_template。语言还做可见文字的字符检查，受众和讲述质量需复看。

- `fixed_order` 可写角色数组或从 1 开始的原页号数组。新建页用输出页号。编辑时按真实部件回读顺序，建页与迁移还核对唯一标题槽。不能据此判断任意语义页序。
- `locked_slides` 限定整页，`preserve_objects` 限定对象。编辑范围可用 `allowed_slides`、`allowed_objects` 和 `allow_notes`。对象示例为 `{"slide":2,"id":3,"cell":[3,2]}`，指定备注用 `{"slide":2,"notes":true}`。页、行、列均从 1 开始，对象 ID 以原稿清单为准。跨模板时不同页面中相同 ID 不代表相同对象。逐项核实复杂样式和动画。
- 在页面计划里用 `why` 说明变动。多页合一时保留主 `source`，再用 `merged_from` 列出其他原页。编辑模式仍须在 `drop` 列出不再单独放映的页。真正删除的页用顶层 `drop_reasons` 记录原因，如 `{"3":"与第二页重复，经任务授权移除"}`。适配器只记录映射，合并内容必须在计划中明确编写。

#### 最终文件

| 交付项 | 验收要点 |
|---|---|
| `result.json` | 保留输入标识及契约原字段。公开接口含 case_id、status、editable_source、export_artifact、content_map、compliance_checks、exceptions。 |
| `presentation.pptx`、`preview.pdf`、`pages/*.png` | 优先在计划中指定 deck_name。旧版默认 deck.pptx 时复制出相同字节的 presentation.pptx。按契约选择明确的相对路径。缺真实导出时 export_artifact 为空值。 |
| `plan.json`、`claim-source.json`、`evidence.json` | 逐页列出主张、角色、秒数、版式、备注、图号、原文短引、来源、定位及绑定。fact_links 将量值、单位和图号指向标题、对象、表格单元格或备注及出处。词面匹配无法证明推导、组别对应或图像解读正确。 |
| `time-record.json`、`notes.md` | 保留计划总时长、各页分配和讲稿。只在确实计时后才把每页 actual_seconds 写入当前 review 的 pages。缺任何页实测值时实际总时长为 null。脚本耗时另见审计。 |
| `changes.json` | 保留原稿差异和 since_previous。检查各页原页号、对象保留或修改、重建、合并、删除和原因。迁移页单列原对象与重建对象。 |
| `compliance.json`、`review.json` | 对照本轮哈希、模板、页数与顺序、工作单、来源、讲稿、导出和实看记录。逐项打开 fail 和 review。只有完成 finish 才有复核文件。 |

#### 契约差异与异常

实际契约优先。支持字段列表、字段描述符、properties、required、required_files、对象、嵌套属性、对象数组、路径数组及常用状态枚举。额外字段可用计划或复核的 `fields` 提供有依据的值，禁止覆盖自动字段。按实际目录生成额外文件，所有引用使用相对 O 的路径，不能指向输入材料或工作区。声明路径本身不能证明文件存在。无法推断的必填值会留空并登记。检查器没有实现完整 JSON Schema，复杂条件应逐项与原文对照。

公开状态 complete 要求可用的源稿、本轮真实 PDF、逐页预览、复核和可满足的契约。未决项、缺真导出、证据不足或检查失败时保留 partial，缺可用源稿时为 blocked。枚举按语义匹配，无法表示的状态要复查。退出码 0 仅表示写出记录。即使有标识别名，也保留平台要求的 case_id，方便原版 run.py 检查是否误用了其他案例的目录。
