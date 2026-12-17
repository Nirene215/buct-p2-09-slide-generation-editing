# 学术 PPT 生成与编辑 · v2

本技能将给定科研材料组织为可讲、可查、可继续编辑的演示稿。适用场景包括按指定母版建页、修订起始稿的局部事实、把既有汇报迁移到目标版式。正式运行依赖案例提供的原件。技能包不含论文答案或预制正式稿件。

## 一次构建

加载 [SKILL.md](SKILL.md)。使用 Python 3.9+，建议 3.12。Harbor 运行时按实际分发路径读取材料，在技能安装目录外执行

```sh
python -B /skills/weekly-skill/scripts/run.py auto
```

指定独立本地目录即可复跑合成示例。从本文件所在目录执行，输入路径需为空或尚不存在。生成示例依赖 PyPI 的 python-pptx 1.0.2。

```sh
python -B example/make_demo.py ../demo-v2/input --v2
python -B scripts/run.py --input ../demo-v2/input --work ../demo-v2/work --out ../demo-v2/output auto
```

输入默认根为 `/input`。先读 case.json、task.md、material.json、artifacts/slide-workorder.json、起始稿和模板。代码自动清点，应用计划、校验工作单，先写可编辑文件再导出。查看 `/app/work/requirements.json`、`decks.json` 与 `plan.auto.json`。自动计划无法理解所有论文语义或自由文本指令，必须回到材料核实。若缺少真实目标文件和研究证据，不能用合成练习补足。

修订时在工作区另存计划副本，切换到 `build PLAN`，可先用 `--draft` 跳过渲染。完整构建后按实际检查填写复核表副本，再执行 `finish REVIEW`。本地命令需保留三个目录参数。步骤与失败处理见 [调用示例](references/example.md)、[工作单及接口](references/authoring.md)、[原件定位](references/sources.md)和[叙事方法](references/story.md)。

## v2 的交付与变化

| 变化 | 具体产物 |
|---|---|
| 自动计划与对象授权 | 将工作单、实际版式、材料与备注合成 plan.json，按原页与对象限制改动。跟踪单元格、备注、受保护内容和连续修改。 |
| 可复查的论据 | claim-source.json 逐页列出主张、引用、图、短引、物理页或 JSON 定位，evidence.json 留存各项校验。 |
| 讲述和迭代 | time-record.json 分开列计划、估算与实测秒数，无实测填 null。changes.json、history.json 记录保留、修改、重建、删除及版本，notes.md 来自真实备注。 |
| 导出和质量检查 | presentation.pptx 是可编辑稿。真实导出成功后有 presentation.pdf、pages/*.png。structure.json 保存对象回读，audit.json、compliance.json 汇总各项检查。 |
| 动态字段 | /app/output/result.json 默认含 case_id、status、editable_source、export_artifact、content_map、compliance_checks、exceptions。输出名和原始字段、类型、枚举以实际 output_contract 为准。 |

`partial` 表示存在缺项或尚待复核，`blocked` 表示无法可靠构建。仅在导出、核对和逐页复核通过后标记 `complete`。不识别的约束会尽量保留供核验，脚本不提供通用自然语言理解或完整 JSON Schema 验证。

## 使用条件

主编辑器及检查逻辑使用标准库。真实自动导出需要 LibreOffice Impress。优先用 Poppler 解析和渲染，支持系统 PATH、常见安装目录以及 `--pdf` 接入同一版本的外部真实 Office 导出。备用读取器和示例依赖见 [requirements.txt](requirements.txt)。可通过系统软件源安装 libreoffice-impress、poppler-utils、fontconfig 及适用字体。平台按所列预装工具运行，无需联网。缺少渲染器或无法看图时保留部分结果，不能伪造验收。

本地验证结果和适用边界见 [SUBMISSION.md](SUBMISSION.md)。GITHUB_URL.txt 保留既有项目地址，该地址未同步本地 v2，在本地请以当前文件为准。
