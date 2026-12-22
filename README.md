# 学术 PPT 生成与编辑 · v3

用原始科研材料、底稿和目标模板制作可编辑的学术报告。适用于从指定模板建页、限定范围纠错和跨模板迁移。每页都保留主张、原文位置、图表依据、讲稿及计划秒数。收到新任务先读 [SKILL.md](SKILL.md)，再对照 [计划与交付接口](references/authoring.md) 和 [最小练习](references/example.md)。

## 快速开始

Python 3.9 及以上版本可运行编辑和核对脚本。合成练习另需 `python-pptx==1.0.2`。在自备环境用 `python -m pip install -r requirements.txt` 安装示例及可选 PDF 工具。正式导出优先使用本地已有的 LibreOffice Impress、Poppler 和模板字体。无需网络服务或密钥。

下面的练习从含 SKILL.md 的目录运行。为它选择一个新的同级目录。草稿阶段能在没有 Office 的环境中验证表格、讲稿和部分交付。

```sh
python -B example/make_demo.py ../demo/input
python -B scripts/run.py --input ../demo/input --work ../demo/work --out ../demo/output scan
python -B scripts/run.py --input ../demo/input --work ../demo/work --out ../demo/output build example/plan.json --draft
python -B scripts/contract_map.py --input ../demo/input --work ../demo/work --out ../demo/output
```

打开输出中的 `presentation.pptx`，检查第 2 页的标题、表格和讲稿是否都为 6.01 mg/L。此时缺 PDF，结果应为 partial。按 [完整示例](references/example.md) 去掉草稿选项重新构建，检查每页真实预览，完成 finish，最后再运行 contract_map.py。

## 处理实际任务

1. 阅读 case.json、task.md、material.json、实际工作单和原件。先扫描底稿、母版和来源，再依据 [证据读取](references/sources.md) 与 [叙事方法](references/story.md) 编写本案计划。固定页数和讲述时间按任务设置。
2. 保持 v1 的 scan、build、finish 顺序。对照原文、真实表格、原图、备注及每页导出件复核。只有其他 Office 软件确实从同版 PPTX 导出时，才能用 `--pdf` 指定外部 PDF。
3. 运行契约适配器。它读取真实文件并生成 `result.json`、`claim-source.json`、`time-record.json`、`changes.json` 和 `compliance.json`。原有计划、证据、讲稿、历史与审计继续保留。检查所有相对路径、待查项和状态。
4. 无 PDF 或证据仍有缺口时保留 partial，缺可交付的 PPTX 时保留 blocked。先修原计划和材料再重建。复杂嵌入对象、图像语义、计算推导、讲述质量与字体替换需要逐页复核。

[作品说明与本地验证](SUBMISSION.md) 记录了四组合成对照的结果及适用边界。未取得隐藏案例或官方对照分。GITHUB_URL.txt 保留历史链接，本地 v3 未发布。
