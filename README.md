# 学术 PPT 生成与编辑 · 第二期参赛作品

> 基于真实科研材料、PowerPoint 母版和起始稿生成或局部编辑可讲的学术 PPTX。适合组会、答辩、同行报告、限时改稿、按模板迁移结果页，尤其需要保留数字精度、原图、引文、讲稿、逐页证据与实际渲染预览时。Use for evidence-grounded academic slide generation and editing with editable templates.

| 项目 | 内容 |
|---|---|
| 赛期 | 第二期 · 北化分站赛（作品提交 2026-12-14 → 12-20；评定 12-21 → 12-25） |
| 赛题 | 学术 PPT 生成与编辑（track：PPT；challenge `ppt-6ad93034`） |
| 技能入口 | [`SKILL.md`](SKILL.md)（技能名 `academic-slide-editor`） |
| 平台题面 | https://play.bohrium.com/challenge/ppt-6ad93034/guide |
| GitHub 加分 | ✅ 有（题面：GitHub 公开作品链接为额外附加分，最高 +5 分；评审无需登录即可打开并找到作品） |

本仓库是「学术 PPT 生成与编辑」赛题的参赛作品，**作品入口就是根目录的 [`SKILL.md`](SKILL.md)**，
脚本、参考文档与示例都在仓库内；配套说明见 [`SUBMISSION.md`](SUBMISSION.md)。

## 目录

| 路径 | 内容 |
|---|---|
| `example/` | 2 个文件：`make_demo.py`, `plan.json` |
| `GITHUB_URL.txt` | 76 B |
| `references/` | 4 个文件：`authoring.md`, `example.md`, `sources.md`, `story.md` |
| `requirements.txt` | 428 B |
| `scripts/` | 5 个文件：`audit.py`, `office.py`, `render.py`, `run.py`, `sources.py` |
| `SKILL.md` | 6133 B |
| `SUBMISSION.md` | 3271 B |
| `README.md` | 本说明 |

## 快速开始

（调用步骤见 [`SKILL.md`](SKILL.md) 与 `references/`。）

## 作品说明（SUBMISSION.md）

## 好任务

组会前发现一处读数抄错，可能要同时修改结论标题、表格、讲者备注。重新排整套稿件容易误改母版和其他页面，只换正文又容易让听众看到两套数字。本作品聚焦这个可复查的问题，让修改以原件为据，留下具体修改位置，保住模板和可编辑对象，同时让接手者能从每页主张回到证据。

## 好作品

入口为 [SKILL.md](SKILL.md)。Agent 读取案例任务和实际科研材料，核对原稿与目标版式，为每页分配主张、讲解时间、来源和备注。只改局部就以起始稿为底。新建页面时从给定模板的真实版式入手。迁移时同时记录旧稿页号和目标版式。

[原件索引](references/sources.md) 保留文件哈希及页、行、表格或媒体定位。[页面计划](references/authoring.md) 描述变更原因和允许操作。脚本把引文中的关键值与保存后的形状、表格单元格或备注逐项核对，检查未改页及模板部件，并输出原稿差异和前一轮差异。PDF 裁图保留原件位置、裁框及图像哈希。对实际导出件核对页数、可读文字、字体和逐页 PNG。最后由 Agent 看图、复查原文及演讲逻辑，按本次案例契约交付。

在平台安装目录运行 `python -B /skills/weekly-skill/scripts/run.py scan`，按 [使用示例](references/example.md) 和 [叙事方法](references/story.md) 完成计划、构建和复核。默认从 /input 读材料，在 /app/work 留下可回退版本，在 /app/output 写可编辑 PPTX、逐页证据、讲稿、实际预览、审计、修改记录和 result.json。入口和编辑器依赖 Python 3.9+ 标准库，真实渲染需 Office 引擎及 PDF 工具。依赖安装和参数见上述示例。

适用范围为常规无宏 PPTX/POTX。复杂动画、嵌入式图表工作簿、公式对象和组合图形不做自动跨模板重建。遇缺图、无可靠数据、无法导出、格式过于复杂或未能完成目检时，保留已完成部分及限制。不得把位图当作精确原始数列。

## 好效果

以下仅为合成练习的本地功能验证。没有平台三个固定案例、白板或基础 Agent 对照，无法给出正式得分、节时比例或相对增益。

- 可复跑示例中，起始页把样本 B 的 6.01 mg/L 写成 6.10 mg/L。编辑后第 2 页标题、表格和备注回到原始读数，样本 A 保留 4.20。对比解包后的文件，只有第 2 页与相应备注的 XML 改变。母版、版式、主题和第 1 页保持原字节。已用 PowerPoint 打开并导出 PDF，逐页检查了两张 PNG。
- 另用空白母版模板测试建页，PowerPoint 可读出备注并导出。用独立读取器确认新表格可逐格读取。另测一页压缩和目标模板迁移。
- 反向测试故意漏改一个表格数字、改错引文、移除原图、篡改裁图哈希以及提交旧版复核记录，均被识别。无导出器时保留部分结果，未生成替代预览。本机的真实导出使用 PowerPoint，未在本机验证 LibreOffice 自动导出分支。

目录只包含技能源码、方法和合成调用示例。二进制演示文件与预览由运行过程生成。
