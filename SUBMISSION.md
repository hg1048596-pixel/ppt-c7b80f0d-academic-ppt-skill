# 「论文转学术 PPT」Skill 提交说明 (`paper-to-academic-ppt`)

> **公开仓库链接**: `https://github.com/hg1048596-pixel/ppt-c7b80f0d-academic-ppt-skill`  
> **运行入口**: `SKILL.md`（Python 3.9+，支持 Harbor `/skills/weekly-skill` 与本地路径执行）

---

## 一、好任务（Why This Task Matters）

科研论文是**连续叙述**（问题—方法—实验—讨论），而学术报告是**页级离散表达**（一页一主张、图表配比、时间节奏与口头讲稿分工）。在实际科研交流中，通用 Agent 或普通文本切片脚本处理“论文转 PPT”时普遍存在七类结构性失真：

1. **主线丢失与段落堆砌**：把 Abstract/正文章节整段裁进文本框，标题停留在 `"Introduction"`、`"Method"` 等空泛标签，听众无法在 3 秒内抓住核心结论。
2. **图表引用错位与幻觉**：幻灯片引用的 `Fig. N` / `Table N` 在原论文中不存在，或页码、章节与图表编号张冠李戴。
3. **示意图与实验数据混用**：将方法框架图（schematic diagram）直接当成定量实验结果（quantitative result）充当实验证据，破坏科研严谨性。
4. **数值与单位失真**：在摘要改写中丢失关键单位（`%`、`ms`、`GB`、`x`）或篡改有效数字精度。
5. **版面溢出与模板破坏**：新建空白页或覆盖原模板的 `slideMaster`、主题色、页脚与页码占位符，导致无法直接用于课题组或会议统一模板，或出现长句溢出、文本重叠。
6. **讲稿与页面同质化**：演讲备注缺失，或直接把页面可见文本逐字复读一遍（parroting），失去口头过渡、实验条件强调与 Q&A 备查价值。
7. **异常降级不透明**：遇到加密 PDF、扫描版无文本层 PDF、图片公式、缺失 `python-pptx`/LibreOffice 渲染器或极简模板时直接崩溃或编造结果，而非如实记录 `uncertainty`。

解决这一链路的真实科研价值在于：**在不代做科研绘图或论文润色的前提下，打通“原始论文取证 -> 模板约束解析 -> Assertion-Evidence 规划 -> 预渲染门禁 -> 可编辑 PPTX 生成 -> 导出渲染审计与契约输出”的全流程可核验闭环**。

---

## 二、好作品（How the Skill Works）

本 Skill（`paper-to-academic-ppt`）围绕 **6 阶段确定性工程流水线 + 4 份可复用契约/参考手册** 构建，全部由 UTF-8 文本脚本与声明式规则组成（共计 19 个提交文件，纯 Python 3.9+ 实现，支持无三方库时的标准库降级路径）：

### 1. 六阶段核心流程（适配 64 次请求 / 900s / 16384 tokens 预算）

| 阶段 | 核心脚本 / 产物 | 关键职责与设计亮点 |
|---|---|---|
| **Stage 1：环境预检与早期契约锁定** | `scripts/preflight_env.py`<br>`scripts/audit_and_export.py --init-partial` | 解析 `/input/case.json`、`task.md`、`environment/resources.yaml`；对多态 `output_contract`（dict / list / JSON Schema / 缺省）归一化为 `output_contract_meta`；计算输入 SHA-256 指纹与加密标记；探测 Python 库与系统工具（`soffice`、`pdftoppm`、`tesseract`、`fc-list`）；**立即写入初始 partial `result.json` 检查点**，防止预算耗尽导致空输出。 |
| **Stage 2：双源解析（论文 + 模板）** | `scripts/parse_paper.py`<br>`scripts/inspect_template.py` | **论文侧**：支持 PDF（`fitz` 双栏阅读序识别 -> `pdfplumber` -> `pypdf` -> `pdftotext` -> 纯标准库 `zlib` 流扫描五级降级）及 `.tex`/`.md`/`.txt`/`.csv`/`.json` 材料；支持低文本页自动 OCR（`--ocr-auto`）、光栅图与矢量区域自动裁剪（`--crop-figures`）、中英文图表编号归一化（`fig:N`/`table:N`）、实验图 vs 示意图启发式分类及数值+单位抽取。<br>**模板侧**：双引擎（`python-pptx` + 纯标准库 `zipfile`+XML 回退）提取母版主题色、字体、页脚/页码保护区、占位符字符容量估算（`estimated_max_chars`），以及 starting deck 现有页面和形状（`shape_id`/`shape_name`/`ph_idx`）。 |
| **Stage 3：Assertion-Evidence 规划** | `references/deck_plan_schema.json`<br>`references/slide_archetypes.md` | 遵循 3/5/10/15 分钟讲演节奏与叙事角色序（`title -> problem -> method -> results -> conclusion`）；每页强制输出完整断言式标题（Assertion Headline）、精简要点/图表/原生表格、严格页级 `evidence[]` 溯源，以及**与页面可见文本分离的四槽位讲稿**（`transition`、`talking_points`、`emphasis_or_conditions`、`qa_backup`）。 |
| **Stage 4：预渲染硬门禁** | `scripts/validate_plan.py --strict` | 在生成 PPTX 前拦截 8 类高危缺陷：`GENERIC_HEADLINE`（空泛标签标题）、`STORYLINE_INCOMPLETE`、`DURATION_BUDGET_MISMATCH`、`OVERFLOW`（超出占位符字符容量）、`MISSING_EVIDENCE`、`HALLUCINATED_REF`（引用不存在的图/表）、`UNGROUNDED_NUMBER`（未落地数值）、`SCHEMATIC_AS_DATA`（将示意图当定量结果）以及 `NOTES_PARROTING_SLIDE`（讲稿与页面 Jaccard > 0.55 或 4-gram 重叠 > 0.40）。规定最多 2 轮严格修复后转入构建并记录残余 `uncertainty`。 |
| **Stage 5：确定性 PPTX 构建与改稿** | `scripts/build_deck.py` | 严格保留模板 `slideMaster`、主题色板与页脚/页码/日期占位符；同时支持 **新建模式（`create_from_template`）** 与 **存量改稿模式（`adapt_starting_deck`：`keep`/`edit`/`reorder`/`delete`/`insert`，支持 `shape_edits` 精准更新非占位符文本框并用 `drop_rel` 安全删页）**；内置等比图片嵌入与图注、原生可编辑表格样式与大表高亮、保守字号缩放（正文不低于 11pt、标题不低于 18pt）及字体缺失审计（`font_audit`）。 |
| **Stage 6：几何审计、渲染导出与契约汇总** | `scripts/audit_and_export.py` | 对输出 `.pptx` 做 ZIP/XML 完整性与可编辑性复读检查、越界/碰撞扫描（负坐标、画布溢出、与页脚或形状重叠）；若存在 `soffice` 与 `pdftoppm`/`fitz` 则真实导出 PDF 与逐页 PNG 并用 `PIL` 检测空白页与边缘裁切（缺失渲染器时如实记录 `render_status: "partial_missing_renderer"` 而绝不伪造图像）；最终拼装符合 `references/result_contract_schema.json` 并完整保留输入 `output_contract` 字段与 `case_id` 的 `/app/output/result.json`。 |

### 2. 适用条件与异常处置机制

- **默认输出与扩展分支**：默认产出可编辑 `.pptx`；当 `case.json` 或 `task.md` 显式强制要求 `beamer`（`.tex`）或 `html` 时，仍先完成 Stage 1–4 证据提取与校验，再转入对应渲染输出并保持 `result.json` 契约一致。
- **确定性异常回退**（详见 `references/error_taxonomy_and_fallbacks.md`）：覆盖加密 PDF、纯图扫描 PDF、图片公式、缺失 `fitz`/`python-pptx`/`fc-list`/`soffice`/`pdftoppm`、极简占位符模板（`insufficient_placeholders`）及页数超限场景。

---

## 三、好效果（Verified Local Evaluation & Ablation Evidence）

> **诚实声明**：以下数据全部来自本地受控测试与合成学术夹具（`local_eval/`）的真实脚本执行结果，用于验证 Skill 组件质量与对照增益，**并非** Harbor 平台隐藏正式案例的测评输出。

### 1. 本地单元与端到端测试通过情况

在 Python 3.9.6 虚拟环境下运行完整本地 `pytest` 测试集（`local_eval/tests/`）：

- **总计 29/29 项测试全部通过（0 failed，耗时 5.83s）**：
  - `test_scripts_unit.py`（12/12 通过）：覆盖跨语言图表编号归一化、缺失 `case.json` 优雅报错、多态 `output_contract`（dict / list / JSON Schema）解析、PDF 章节/图表/矢量区域裁剪提取、加密与扫描 PDF 诚实检测、`.tex` 辅助材料与纯标准库 `zlib` PDF 解析回退、`python-pptx` vs 纯标准库 XML 模板双引擎检查、`validate_plan.py` 全类错误拦截、缺失 `python-pptx` 时 `build_deck.py` 诚实 partial 回退，以及 `--init-partial` 早检查点。
  - `test_e2e_pipeline.py`（3/3 通过）：覆盖（1）标准科研模板从零建稿端到端交付、（2）基于既有 `starting_deck.pptx` 的 `keep/edit/insert/delete` + `shape_edits` + `drop_rel` 完整性改稿、（3）极简模板（仅 Title/Blank）+ 加密 PDF + 扫描 PDF + `.tex` 补充材料混合场景下的诚实 `uncertainty` 与 JSON Schema `output_contract` 保真输出。
  - `test_regression_challenger.py`（5/5 通过）：覆盖 `adapt_starting_deck` 删页后再插页无 `partname` 冲突、小写 `k` 数值（如 `12.4k`）提取与校验一致性、嵌套 JSON Schema `output_contract` 与 `--init-partial` 诚实检查点、无虚拟环境三方库时的纯标准库 Python 3 流水线运行，以及 `results` 页误用示意图与中英混排讲稿复读边界拦截。
  - `test_submission_compliance.py`（9/9 通过）：验证 `submission/` 满足 `<= 50` 文件、单文件 `<= 500 KB`、总大小 `<= 2 MB`、100% UTF-8 文本、零二进制文件/软链接/密钥泄露、`SKILL.md` YAML frontmatter 与内部路径引用一致、`SUBMISSION.md` 与 `GITHUB_URL.txt` 合规及 Python 3.9 语法兼容。

### 2. 受控 Baseline vs. Skill Pipeline 对照消融结果

在完全相同的输入（6 页合成科研论文 `sample_research_paper.pdf`，含 2 张图与 1 张表；16:9 学术母版 `academic_template.pptx`；约束 `max_slides = 8`, `duration_minutes = 10`）下，对比 **Baseline（朴素分页文本切块入页）** 与 **Skill Pipeline（完整 6 阶段流程）**，实测结果来自 `local_eval/ablation_report.json`：

| 评估指标 | Baseline（朴素切块） | Skill Pipeline（6 阶段） | 增益 (Delta) |
|---|---:|---:|---:|
| **页级证据可追溯率** (`Evidence Traceability Rate`) | 0.0% | **100.0%** | **+100.0 pp** |
| **图表引用准确率** (`Figure/Table Ref Accuracy`) | 100.0% | **100.0%** | 0.0 pp |
| **示意图与实验数据隔离度** (`Schematic-vs-Data Integrity`) | 83.3% | **100.0%** | **+16.7 pp** |
| **数值与单位保真度** (`Numeric & Unit Fidelity`) | 100.0% | **100.0%** | 0.0 pp |
| **模板母版与页脚保留率** (`Template & Footer Preservation`) | 0.0% | **100.0%** | **+100.0 pp** |
| **版面零溢出合规率** (`Layout Overflow Compliance`) | 83.3% | **100.0%** | **+16.7 pp** |
| **讲稿与页面文本分离度** (`Speaker-Notes Separation`, `1 - Jaccard`) | 38.2% | **90.5%** | **+52.3 pp** |
| **四槽位结构化讲稿完整率** (`Structured Notes Completeness`) | 0.0% | **100.0%** | **+100.0 pp** |
| **端到端确定性脚本耗时** (`End-to-End Runtime`) | 0.017 s | 0.831 s | +0.81 s |

从受控对照数据可以看出：在不增加人工后期修页负担的前提下，Skill Pipeline 以不足 1 秒的脚本执行开销，将页级证据可追溯率、模板/页脚保留率与结构化讲稿完整率从 `0.0%` 提升至 `100.0%`，消除了示意图误用（`83.3% -> 100.0%`）和版面溢出（`83.3% -> 100.0%`），并将讲稿与页面文字的独立度从 `38.2%` 提高至 `90.5%`。
