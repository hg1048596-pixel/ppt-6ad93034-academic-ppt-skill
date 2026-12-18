# 本地自测与基线对照报告（本地自测，非平台评分）

> **重要声明**：本报告中的所有运行记录、校验统计与对照结果均来自本地合成夹具与公开论文（arXiv:1706.03762《Attention Is All You Need》）的**本地自测**，不代表平台正式测试案例表现，也不构成任何平台评分。

## 1. 本地测试环境与工具链

- **Python 环境**：Python 3.9.6（`.venv`），`python-pptx==1.0.2`、`pymupdf==1.26.5`、`pillow==11.3.0`、`lxml==6.2.1`、`pypdf==6.21.4`
- **导出渲染器**：`LibreOffice 26.8.3.1 082986e0cae7a351ff1aec9515dba3c453aec5c0`（macOS DMG 挂载路径 `/Volumes/LibreOffice/LibreOffice.app/Contents/MacOS/soffice`）
- **未安装/未本地实测项**：本地未安装 `poppler`（`pdftotext`/`pdftoppm`）、`tesseract` 与 `fc-list`，因此 `PPTKIT_NO_FITZ=1` 降级分支由 `pypdf` 完成文本提取（`pdftoppm` 整页截图回退及扫描件 OCR 未在本地触发）。

## 2. 执行命令与核心结果汇总

### 2.1 一键端到端自测（`bash submission/tests/selftest.sh`）

1. **生成合成输入夹具**：
   ```bash
   .venv/bin/python submission/tests/make_fixtures.py --out-input localtest/input
   ```
   生成 `target-template.pptx`、`starting-deck.pptx`（4 页）、`artifacts/slide-workorder.json`、`case.json`、`material.json`。

2. **输入勘察（`inspect`）**：
   ```bash
   .venv/bin/python submission/scripts/pptkit.py inspect --input localtest/input --work localtest/work --output localtest/output
   ```
   提取 15 页 PDF 文本、`fulltext.txt`、章节定位、10 处图表/表格裁切候选（含 `fig1_p3.png`、`fig2_p4.png`），并生成模板母版/版式/主题 XML C14N 指纹 `template_fingerprint.json`。

3. **生成模式（`generate`，8 页中文组会汇报，10 分钟）**：
   ```bash
   .venv/bin/python submission/scripts/pptkit.py run \
     --plan submission/examples/example-deck_plan.generate.json \
     --input localtest/input --work localtest/work --output localtest/output_sh
   ```
   - `presentation.pptx`（8 页）可由 `python-pptx` 正常重新打开，并成功导出 `presentation.pdf`（8 页）与 8 张 `preview/slide_NN.png`。
   - `result.json` 完整包含 `output_contract` 要求的全部 7 个字段（`case_id="LOCAL-TEST-1"`, `status="completed"`, 17 个产物文件）。
   - `compliance_checks.json`：**10 pass, 1 warn, 0 fail, 1 skipped**（`edit_preservation` 在生成模式下为 `skipped`；唯一 `warn` 为 `render` 检测出本地环境未安装 `Calibri` 而被 LibreOffice 替换为 `Carlito`；`title_misses=[]`，`bounds_violations=[]`）。
   - `number_verification`：正文与表格共 84 个数值 token 全部匹配源语料（`unmatched: []`）；`quote_verification` 全部匹配；`image_integrity` 2 张嵌入插图无裁剪且无纵横比失真；`timing` 600s / 600s（误差 0%）。

4. **编辑模式（`edit`，基于 4 页起始稿保留 2 页、改写 1 页、删除 1 页、新增 1 页）**：
   ```bash
   .venv/bin/python submission/scripts/pptkit.py run \
     --plan submission/examples/example-deck_plan.edit.json \
     --input localtest/input_edit --work localtest/work_edit_sh --output localtest/output_edit_sh
   ```
   - `compliance_checks.json`：**11 pass, 1 warn, 0 fail, 0 skipped**（唯一 `warn` 仍为 `render` 的 `Calibri` 字体替换提示）。
   - `edit_preservation`：未编辑的 Slide 1 与 Slide 2 经 XML C14N 哈希比对与 `starting-deck.pptx` 完全一致（`c14n_identical: true`）。
   - `diff/slide_diff.md`：准确记录 Base Slide 4 中 `27.1 BLEU (outdated draft number)` 原地替换为 `28.4 BLEU (Transformer big, Table 2)` 及新增 Slide 4。
   - 多轮构建版本管理：此前在 `localtest/output` 与 `localtest/output_edit` 上重复运行 `run` 时，均自动归档 `versions/presentation_vN.pptx`、`versions/deck_plan_vN.json` 并追加 `change_log.jsonl`。

5. **负向测试（注入错误数字与超长段落）**：
   将 Slide 6 的 `28.4` 改为错误数值 `28.9`，并向 Slide 2 追加 200 词超长段落后运行 `pptkit.py run`（`localtest/output_neg`）：
   - `compliance_checks.json`：**7 pass, 4 warn, 0 fail, 1 skipped**；
   - `number_verification` 精准捕捉到唯一未匹配数值 `{"slide": 6, "token": "28.9"}`（83 个 token 中仅此 1 项告警）；
   - `overflow` 精准告警 `overflow_risk_slides: [2], shrunk_slides: [2]`；
   - `density` 精准告警 `{"slide": 2, "issue": "long_bullet:words=200,cjk=0"}`。

6. **无 PyMuPDF 降级测试（`PPTKIT_NO_FITZ=1`）**：
   ```bash
   PPTKIT_NO_FITZ=1 .venv/bin/python submission/scripts/pptkit.py inspect \
     --input localtest/input --work localtest/work_nofitz --output localtest/output_nofitz
   ```
   成功降级至 `pypdf` 提取全部 15 页正文、24 个章节标题及 9 处图表/表格标题（`Figure 1`–`5`, `Table 1`–`4`）。

## 3. 朴素基线对照表（本地自测，非平台评分）

使用 `tests/naive_baseline.py` 将 `paper.pdf` 各页正文直接粘贴入空白版式文本框生成 `naive.pptx`（8 页），并与本 Skill 生成的 `output_sh/presentation.pptx` 在相同 `pptkit.py check` 口径下对比：

| 检查维度 | 朴素基线 (`naive.pptx`) | 本 Skill 生成稿 (`output_sh/presentation.pptx`) |
|---|---|---|
| 总体检查统计 | 3 pass / 3 warn / 2 fail / 4 skipped | **10 pass / 1 warn / 0 fail / 1 skipped** |
| 模板继承 (`template_inheritance`) | **warn**（`257` 处显式字体覆盖） | **pass**（`0` 处显式字体覆盖，母版/版式/主题完全继承） |
| 讲稿备注 (`notes_present`) | **fail**（第 2–8 页全部缺失备注） | **pass**（全部非标题页均含讲稿备注） |
| 证据来源 (`sources_present`) | **fail**（无来源映射） | **pass**（全部非标题页均含定位与原文 quote） |
| 原文引文核验 (`quote_verification`) | skipped（无规划文件） | **pass**（全部 quote 匹配原文语料） |
| 数值一致性 (`number_verification`) | pass（139 个原文粘贴 token） | **pass**（84 个提炼后数值 token 全部原文匹配） |
| 页面密度 (`density`) | **warn**（全部 8 页超载，每页 17–66 行） | **pass**（0 条超载告警） |
| 嵌入式图表 (`image_integrity`) | pass（0 张图，无论文原图） | **pass**（2 张提取原图，无裁剪、无纵横比失真） |
| 导出渲染 (`render`) | warn（8/8 页，缺失 Calibri） | warn（8/8 页，`bounds_violations=[]`，仅提示缺失 Calibri 被替换为 Carlito） |
| 演讲时长 (`timing`) | skipped | **pass**（600s / 600s，误差 0.0%） |

## 4. 预览核查备注

人工使用图像查看工具检查 `localtest/output/preview/slide_01.png`、`slide_03.png`、`slide_06.png` 及 `localtest/output_edit/preview/slide_03.png` 后确认：
- 标题、正文、表格、提取插图（`Figure 1`）、图注、来源行与页脚/页码之间无重叠、无截断，且表格在 4:3 模板下居中对齐右侧区域；
- **本地环境限制记录**：在 macOS 本地挂载的 `LibreOffice 26.8.3.1` 导出 PDF 中，英文字体被替换为 `Carlito`/`LiberationSans`/`LiberationSerif`/`LinuxLibertineG`，且该本地 LibreOffice 未向 PDF 嵌入中文字体（导致 PNG 预览中中文字符位置空白，而 PDF 文本流中仍保留完整 UTF-8 中文文本）。此现象与模板字体配置及本地宿主环境字库有关，在有完整 Noto CJK / 中文字库的容器环境中需以实际环境字体检测结果为准。
