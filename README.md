# Academic Presentation Generation and Editing (`weekly-skill`)

一个面向科研汇报场景的可复用 Agent Skill，用于从论文 PDF 与科研材料出发生成或编辑可编辑 `.pptx` 演示稿，严格继承母版/布局/主题，绑定页级证据定位与原文字段，执行 LibreOffice 渲染导出与多维自动核验，并维护可追溯的版本与差异记录。

## 目录结构

```
submission/
├── SKILL.md                             # Agent 调用主指令（含 frontmatter name: weekly-skill）
├── README.md                            # 完整使用说明、参数、依赖与边界
├── SUBMISSION.md                        # 好任务 / 好作品 / 好效果 提交说明
├── GITHUB_URL.txt                       # GitHub 公开仓库地址
├── CHANGELOG.md                         # 版本变更记录
├── requirements.txt                     # Python 依赖清单
├── scripts/
│   └── pptkit.py                        # 确定性 CLI 工具（inspect / build / export / check / finalize / run / render-page）
├── references/
│   ├── deck_plan_schema.md              # deck_plan.json 结构与编辑操作规范
│   ├── method_and_rules.md              # 叙事主线、主张式标题、密度与证据规则
│   └── exceptions.md                    # 异常清单与降级处理策略
├── examples/
│   ├── example-input.json               # 公开接口示例（源自题目资源）
│   ├── example-workorder.json           # 合成工单示例
│   ├── example-deck_plan.generate.json  # 生成模式规划示例
│   ├── example-deck_plan.edit.json      # 编辑模式规划示例
│   └── example-result.json              # 结果输出示例（非正式案例结果）
├── tests/
│   ├── make_fixtures.py                 # 构造本地模板、起始稿与工单夹具
│   ├── naive_baseline.py                # 朴素基线（直接粘贴原文段落）用于对照
│   └── selftest.sh                      # 端到端自测脚本
└── evidence/
    └── selftest_report.md               # 本地自测与对照实测记录（非平台评分）
```

## 依赖与安装

- **必需**：Python 3.8+，`python-pptx >= 0.6.21`（`pptkit.py` 在缺失时会自动尝试 `pip install python-pptx` 一次）。
- **推荐**：`pymupdf`（`fitz`，用于高精度 PDF 文本、分块及图表区域裁切）、`pillow`。若未安装 `pymupdf`，会自动降级至 `poppler`（`pdftotext` / `pdftoppm`）或 `pypdf`。
- **导出渲染**：`LibreOffice`（`soffice`），用于将 `.pptx` 转为 `.pdf` 及页面预览 `.png`。可通过环境变量 `PPTKIT_SOFFICE` 显式指定 `soffice` 可执行文件路径。若缺失或失败，会保留有效的 `.pptx` 与 `result.json` 并如实标注 `status: "partial"` 与 `export_failed`。
- **可选**：`tesseract`（扫描版 PDF 页 OCR）、`fc-list`（检测主题字体是否安装）。

安装 Python 依赖示例：
```bash
pip install -r requirements.txt
```

## 核心 CLI 参数与用法

`scripts/pptkit.py` 默认路径为 `--input /input --work /app/work --output /app/output`，均可通过参数覆盖：

1. **输入勘察与源提取**：
   ```bash
   python3 scripts/pptkit.py inspect --input /input --work /app/work --output /app/output
   ```
   输出 `work/inspect.json`、`work/inspect_summary.md`、`work/template_fingerprint.json`、`work/source/<stem>/page_NNN.txt` 与 `fulltext.txt`，以及裁切后的图表 `work/figures/*.png`。

2. **一键构建、导出、核验并汇总**：
   ```bash
   python3 scripts/pptkit.py run --plan /app/work/deck_plan.json --input /input --work /app/work --output /app/output
   ```
   依次执行 `build` -> `export` -> `check` -> `finalize`，输出 `presentation.pptx`、`presentation.pdf`、`preview/slide_NN.png`、`compliance_checks.json`、`content_map.json`、`claim_source.md`、`timing.md`、`change_log.jsonl`、`change_log.md`、`diff/slide_diff.md`（编辑模式）与 `result.json`。

3. **分步调用与辅助命令**：
   - `build --plan PLAN --out OUT/presentation.pptx`
   - `export --pptx OUT/presentation.pptx`
   - `check --pptx OUT/presentation.pptx [--plan PLAN] [--pdf PDF]`（不带 `--plan` 时可用于评估基线或任意 `.pptx`）
   - `finalize --plan PLAN --pptx OUT/presentation.pptx`
   - `render-page --pdf PAPER.pdf --page N [--clip x0,y0,x1,y1] --out fig.png`

## 适用边界与已知限制

- **适用**：标准科研论文（PDF/文本）与结构化研究材料向组会、答辩、评审或会议报告 PPT 的生成；以及在保留未改动页和母版样式前提下按指令修订已有 `starting-deck.pptx`。
- **不适用**：无源材料的凭空创作；对位图图表进行自动数值逆向抽取；代替专业排版软件进行自由美术动画设计。
- **已知限制**：
  - 表格区域裁切（`tableN_pP.png`）采用标题下延 45% 页高的启发式边界，复杂跨栏表格建议用 `render-page --clip` 精调或优先采用带引用定位的结构化重绘表格。
  - 若运行环境未安装模板主题字体（如 `Calibri`），LibreOffice 导出 PDF 时会发生字体替换，脚本会在 `compliance_checks.render` 与 `exceptions` 中如实报告。
  - `overflow` 估算基于字符宽度的启发式模型（CJK 按 `1.0·pt`、拉丁字符按 `0.52·pt`），极端混排或特殊模板仍应结合导出 PDF 与 PNG 预览核查。
