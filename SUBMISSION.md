# 学术 PPT 生成与编辑（ppt-6ad93034）提交说明

## 一、好任务：解决什么真实问题，为什么值得做

科研人员在组会汇报、开题中期、学术答辩与项目评审中，需要将几十页的论文或研究材料浓缩为可讲述、可核对的幻灯片。然而，直接使用通用 Agent 往往出现高度集中的失效：
1. **整段粘贴与信息过载**：把摘要或正文大段塞进文本框，缺乏页级叙事角色与讲稿分离；
2. **事实漂移与数据编造**：关键数值按印象取整或抄错，图表与正文定位脱节，甚至插入占位图或凭空曲线；
3. **破坏模板与改坏旧页**：直接覆盖模板字体配色与页脚风格，或在编辑模式下修改一页时破坏母版或误改未要求变动的页面；
4. **导出不可核验、版本不可回溯**：缺少导出 PDF/PNG 的边界与字体检查，多轮迭代后找不到上一版或说不清每轮改动理由。

围绕“学术 PPT 生成与编辑”构建可复用 Skill，将 Agent 的推理能力限制在“内容取舍、页序规划、证据绑定”，而把模板继承、防裁切排布、渲染导出、数值/引文回溯和逐页 diff 交给确定性脚本，能够在 64 次调用 / 900 秒的受限预算下稳定交付可编辑、可复核的演示文稿。

## 二、好作品：Skill 怎么用，关键流程与适用条件

本作品（`weekly-skill`）以 `SKILL.md` 为入口，核心由确定性工具 `scripts/pptkit.py` 及三份规范文档（`references/deck_plan_schema.md`、`references/method_and_rules.md`、`references/exceptions.md`）构成：

- **第一步 `inspect`**：扫描 `/input`，自动提取 `case.json`、`material.json`、`slide-workorder.json` 约束提示，记录模板/起始稿的母版、版式、主题字体及 C14N XML 指纹，按页提取 PDF 文本（支持 `PyMuPDF` 与 `poppler`/`pypdf` 双重降级及 OCR 钩子）并自动定位裁切图表与表格预览。
- **第二步规划 `deck_plan.json`**：Agent 只需一次读取关键页正文并写出结构化 `deck_plan.json`，明确每页 `role`、主张式 `title`、精简 `bullets`、讲稿 `notes`、耗时 `time_sec` 以及带原文逐字 `quote` 的 `sources` 定位；编辑模式下通过 `keep_slide` 与 `edits` 精确指定保留页、修改页、新增页与删除页。
- **第三步 `run`（`build` -> `export` -> `check` -> `finalize`）**：
  - `build`：严禁覆盖模板 `typeface` 与主题色，支持按角色匹配版式、等比缩放不裁剪插图（`cropped=false`）、克隆页脚与动态页码域、注入 `来源/Source:` 行、溢出自动步降字号，并在多次迭代时自动归档 `versions/presentation_vN.pptx` 与 `change_log.jsonl`；在 `edit` 模式下，未编辑的 `keep_slide` 保持 XML 规范化（C14N）逐字节一致，文本替换采用 run 级保留格式替换。
  - `export`：调用 LibreOffice 导出真实 `presentation.pdf` 与 `preview/slide_NN.png`。
  - `check` & `finalize`：自动核验 12 项合规指标（页数、母版继承、编辑保留与 `slide_diff.md`、备注、来源、原文引文匹配、数字逐一核对、PDF 页面与越界/字体检查、图片完整性、溢出、密度、时长），最终生成满足 `output_contract` 的 `result.json` 与 `claim_source.md`、`timing.md`、`change_log.md`。

**适用条件**：适用于给定 `target-template.pptx`（或缺失时降级 16:9 默认模板）、`starting-deck.pptx`（编辑模式）、论文 PDF/文本及工单约束的学术 PPT 生成与修订任务；不适用于无源材料的虚构创作或从位图图像逆向提取未公布的原始实验数值。

## 三、好效果：本地自测与朴素基线对照

我们在本地以公开论文《Attention Is All You Need》（arXiv:1706.03762）配合合成模板、起始稿与工单进行了完整端到端自测，并通过 `LibreOffice 26.8.3.1` 实测了 PDF 导出与 PNG 预览渲染（详细命令、检查日志与结果见 [evidence/selftest_report.md](evidence/selftest_report.md)，均为本地自测记录，不虚构或冒充平台评分）：
- **生成模式（8 页中文组会汇报，10 分钟）**：`10 pass / 1 warn / 0 fail / 1 skipped`，`result.json` 状态为 `completed`。模板母版/版式/主题 100% 继承（0 次显式字体覆盖），84 个正文与表格数值全部在原文语料中匹配通过，所有引文与页级定位验证通过，2 张提取原图按比例无裁剪嵌入，600 秒时长精确对齐；导出 PDF（8 页）无页边界越界，唯一 `warn` 为本地缺少 `Calibri` 字体而被 LibreOffice 替换为 `Carlito`；
- **编辑模式（4 页修订）**：`11 pass / 1 warn / 0 fail / 0 skipped`。保留的 Slide 1 与 Slide 2 经 XML C14N 哈希比对与起始稿完全一致（`c14n_identical: true`），`27.1 BLEU` 精确原地更新为 `28.4 BLEU` 并输出 `diff/slide_diff.md`；
- **负向测试、降级与朴素基线对照**：向 `check` 注入错误数字 `28.9` 与 200 词超长段落后均被准确告警（`7 pass / 4 warn / 0 fail / 1 skipped`）；`PPTKIT_NO_FITZ=1` 下通过 `pypdf` 成功完成 15 页文本与 9 处图表标题提取；相比直接复制原文段落的朴素基线（`3 pass / 3 warn / 2 fail / 4 skipped`，257 次显式字体覆盖、缺失第 2–8 页备注与全部来源映射、8 页全部触发内容密度告警且无插图），加载本 Skill 后消除了模板破坏、信息过载与无据可查问题。
- **本地限制如实说明**：本地挂载版 macOS LibreOffice 导出时未嵌入中文字体（PNG 中中文字符未绘制，PDF 文本流保留完整 UTF-8 中文），且本地未安装 `poppler`/`tesseract`/`fc-list`，已作为环境限制在自测报告与异常机制中如实记录。
