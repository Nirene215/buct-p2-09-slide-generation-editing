# 安装与最小调用示例

本例完全合成，用于检验入口和可编辑性。与正式案例、平台白板和得分无关。

## 运行条件

| 用途 | 来源、版本与安装 |
|---|---|
| 入口、索引、编辑、结构审计 | 本目录随附的 Python 源码，Python 3.9+ 标准库，建议 3.11 或 3.12，使用系统 Python 或 python.org 发行版。无网络服务或外部密钥。|
| 真实预览 | 系统仓库 LibreOffice Impress 7.x 或更高版本，PATH 可找到 soffice 或 libreoffice。建议 Poppler 22.x 或更高版本，包含 pdftotext、pdftoppm、pdfinfo、pdffonts。Debian/Ubuntu 自备机可安装 `apt-get install libreoffice-impress poppler-utils fontconfig fonts-noto-cjk`。优先使用环境已配工具，平台离线时不要依赖临时安装。|
| 备用 PDF 读取与栅格化 | Poppler 缺失时可使用 PyPI 的 `PyMuPDF>=1.23`，或按 [原件定位](sources.md) 安装 pypdf、pypdfium2 与 Pillow。它们不能把 PPTX 导出为 PDF。|
| 示例输入生成器 | 独立示例才用到 PyPI 的 `python-pptx==1.0.2` 和它提供的默认母版。自备环境用 `python -m pip install python-pptx==1.0.2`。正式运行无需此包，也不会读取示例。|

将本目录作为一个整体提供给 Agent，入口为同级 SKILL.md。在平台安装位置使用绝对路径 `/skills/weekly-skill/scripts/run.py`。本地可直接在本目录运行，无须注册或修改全局配置。对照实际环境清单和 `python --version`、`soffice --version`、`pdftoppm -v` 检查可用性。按模板需求用 `fc-match` 核对实际字体，与 audit.json 的声明和导出字体比对。字体缺失优先改用任务允许的同类可显示字体并记录，禁止宣称丢失字体已保留。

## 示例输入与任务

将下面的请求交给加载此技能的 Agent，或按命令逐步运行。

> 阅读这个合成练习的 task.md。给实验室组会做 60 秒的英文两页汇报。依据 readings.csv 纠正 starter.pptx 第 2 页的样本 B 读数，同时核对标题、可编辑表格和讲稿。保持第一页和模板不变。按 case.json 交付演示稿、预览、证据及修改记录。

示例生成器写入 task.md、case.json、两页的真实起始稿、研究设计 study.txt 和原始读数 readings.csv。其中第 3 行是 `B,6.01`，底稿把该值误排成 6.10。计划为 [example/plan.json](../example/plan.json)。生成器拒绝写入非空输入目录。

## 在本地运行

以下命令从技能目录启动。选一个此前不存在、位于技能目录**外**的练习目录。Windows PowerShell 中也可逐行运行，若未配置 python，请改成实际解释器路径。

```sh
python -B example/make_demo.py ../demo/input
python -B scripts/run.py --input ../demo/input --work ../demo/work --out ../demo/output scan
python -B scripts/sources.py read ../demo/work readings.csv L1 L2 L3
python -B scripts/run.py --input ../demo/input --work ../demo/work --out ../demo/output build example/plan.json
```

查看 `../demo/output`。若本机只有 PowerPoint，保留第一次构建的源稿，在真实 PowerPoint 中将该稿导出至 `../demo/work/office.pdf`，再在最后一条命令末尾追加 `--pdf ../demo/work/office.pdf` 运行。此为本地可选退路。平台默认路径直接自动导出，不要求人工作图或提供示例 PDF。

逐页对照原稿、PDF 和 PNG，检查第一张的文字与备注完全保留，第二张标题、表格第 3 行第 2 列、备注均为 6.01，样本 A 保留 4.20，单位为 mg/L。复开验证表格仍可逐格编辑。检查 evidence.json 每个绑定、changes.json 两页差异、audit.json 渲染状态。复制 `../demo/work/review-form.json` 为同目录 `review.json`，按 [逐页复核说明](authoring.md) 填入实际发现。有本版真实 PDF 且已完成逐页复核时才执行 finish。无 PDF 时跳过下面这条命令，直接做契约映射。

```sh
python -B scripts/run.py --input ../demo/input --work ../demo/work --out ../demo/output finish ../demo/work/review.json
```

## 核对最终记录

```sh
python -B scripts/contract_map.py --input ../demo/input --work ../demo/work --out ../demo/output
```

原始练习使用旧的八个字段。此处是**有真实 PDF 且已复核**时的结果节选，省略 slides、sources 和 changes，完整结构以输出文件为准。

```json
{
  "case_id": "synthetic-nitrate-edit",
  "status": "complete",
  "pptx": "presentation.pptx",
  "pdf": "preview.pdf",
  "uncertainty": []
}
```

如需试验公开七字段，在新的练习目录中运行生成器，首次 scan 前把合成 `case.json` 的 `output_contract` 换为下列数组，然后照常执行前述步骤。正式运行时保留实际输入。

```json
["case_id","status","editable_source","export_artifact","content_map","compliance_checks","exceptions"]
```

没有 Office 渲染器时，或 build 使用 `--draft` 时，结果为 partial，export_artifact 为 null。打开 exceptions 查看原因。逐项比对 content_map 与 claim-source.json、compliance_checks 与 compliance.json。讲稿计划为 25 秒和 35 秒。没有试讲时，time-record.json 的 actual_seconds 应为空值。将合成练习的计划副本中表格替换值故意改错，保留原引文和绑定，再跑草稿与适配器，可在审计中定位到错误的单元格。
