# 论文转学术 PPT Skill 提交说明

## 一、好任务

把一篇科研论文转化为可用于组会、研讨会或顶会汇报的 PPT，本质上不是“把正文段落按章节切块贴进幻灯片”，而是一次**面向听众、时长与模板约束的证据锚定重写**。

在真实科研与自动评测场景中，通用 PPT 工具或无 Skill 的通用 Agent 反复暴露六类导致“无法直接上台交付”的顽疾：

1. **主线与表达失真**：标题停留在“Method / Results”标签而非可讲结论（Action Title）；摘要整段粘贴、表格先于主实验图出现、标题提及的公式未出现在当页，或遗漏核心定量表数据；
2. **证据断裂与幻觉**：引用正文中不存在的图/表编号、虚构定理或猜想陈述、将示意图误说成实验证明、或把已有基线说成本论文结果；
3. **数学符号与单位退化**：在幻灯片正文、表格与公式卡中残留裸 ASCII 上下标（如 `x_i`、`e^(-E)`、`10^4`），将下标负号误转为上标逆号，或把论文原文 Unicode 科学单位（`μM`、`μm`、`±`）退化为 ASCII（`uM`、`um`、`+-`）；
4. **渲染版面失真与检验盲区**：仅检查静态 PPTX XML 高度，漏检 LibreOffice 导出时表格行自动撑高引发的真实文字重叠；表格/图注/指标条跌破 14pt；新建文本框泄漏 `Arial`/`Calibri` 字体；深色顶栏模板无起始稿时标题字色变暗；或高密度矢量图聚类 `O(N²)` 卡死拖爆 900s 预算；
5. **渲染不同步与半写损坏**：修改 `presentation.pptx` 后未同步重渲染 PDF/PNG 或未刷新 SHA-256 哈希，或在超时强杀时残留截断损坏的 PNG 与未完成的占位 `result.json`；
6. **备注与可复核性缺失**：无非重复讲解备注，无 PDF 字体嵌入与缺字豆腐块检查，也无“题面必讲点 → 实际页码”的核查映射。

本课题聚焦“**可讲、可核验、可编辑、可复现、准时交付**”五项刚性标准，服务高频日常科研汇报场景。

---

## 二、好作品

本作品实现为**三阶段原子化、证据锚定的学术 PPT 生成与自审修订 Skill**（`paper-to-academic-ppt`），核心设计哲学是：**确定性脚本承担抽取、表结构与科学指数还原、占位符保护、渲染、多维事实/版面校验与自审清单生成；模型专注动作标题、叙事取舍与原文引证；`pre` / `post` / `review` 三步原子闭环保证弱/强模型都能充分利用 900s 预算（止损线 650s）消除事实与版面缺陷**。

### 架构与执行流程图

```mermaid
flowchart LR
    IN["/input (PDF + case.json + task.md + 模板/起始稿)"] --> PRE["pipeline.py pre\n(探测+限时抽取+矢量/栅格裁切\n+ 指数保真表解析 + 章节清单)"]
    PRE --> DIG["work/digest.md (<=9.5 KB)\n(含主实验章节与核验 Markdown 表)\n+ 零事实错 slide_plan 骨架"]
    DIG --> LLM["模型编辑 slide_plan.json\n(动作标题 + 全章节覆盖 + 原文表/指数 + 非重复备注)"]
    LLM --> POST["pipeline.py post --strict (原子事务)"]
    POST --> B["build_deck.py\n(零静默丢内容: 单栏模板动态分双栏\n+ Greek-safe公式回退 + 整Token Source)"]
    B --> R["render_and_record.py\n(SAL_USE_VCLPLUGIN=svp 单次PDF\n+ 100-DPI 原子PNG + contact_sheet + 字体/豆腐块审计)"]
    R --> C["check_deck.py\n(硬错门禁: 内容一致性/指数剥离/过期附录定位\n+ 图表定理绑定 + 主章节覆盖 + 渲染重叠)"]
    C --> A["assemble_result.py\n(原子写 result.json + 全契约映射\n+ 去重传递扫描页/字体 uncertainty)"]
    A --> QA{"elapsed < 650s 且未满2轮 ?"}
    QA -- "是" --> REV["pipeline.py review\n生成逐页 work/review_todo.md\n+ 目检 contact_sheet.png"]
    REV --> POST
    QA -- "否 / 0待修项" --> DONE["交付 /output"]
```

### 输入 / 输出契约与核心模块

- **输入**：`/input/` 下的论文 PDF、`case.json`（任意嵌套字段名自适应解析）、`task.md`，以及可选 `.pptx`/`.potx` 模板或待修订起始 deck（自动过滤评测参考文件如 `expected.md`）。
- **核心输出**：`/app/output/` 下的 `presentation.pptx`、`presentation.pdf`、`previews/slide_01..NN.png`、`previews/contact_sheet.png`、`evidence_map.json/csv`、`render_record.json`、`validation_report.json` 与完全映射 `output_contract` 且无空字段的 `result.json`（含 `requirements_coverage`、`uncertainty` 与 `"原问题 → 处理方式"` `change_log`）。

| 模块 | 路径 | 核心职责 |
| :--- | :--- | :--- |
| 一屏执行清单 | `SKILL.md`（47 行） | `pre → digest.md 编辑 → post --strict → review → 修正 → post --strict`（最多 2 轮、650s 预算止损线）强制自审闭环；明确禁止提前早停，确保完整覆盖主实验章节、精确保留科学计数法指数与原表行标签。 |
| 三阶段原子编排 | `scripts/pipeline.py` | `pre`（探测+抽取+`<=9.5 KB` 含核验 Markdown 表与主章节清单的 `digest.md`+零事实错主正文 `slide_plan.json` 骨架+checkpoint）、`post`（构建→渲染→校验→组装原子闭环）与 **`review`（逐页生成带原文引证与修复动作的 `work/review_todo.md`）**。 |
| 环境、题面与规则加载 | `scripts/env_and_case.py`、`scripts/common.py` | `SAL_USE_VCLPLUGIN=svp` 探测工具与字体；解析 `case.json`/`task.md` 生成 `task_requirements`；统一加载 `rules/presentation_rules.yaml` 驱动构建/渲染/校验/止损阈值；动态检测起始稿草稿形状与 `.potx` 转换。 |
| 高清抽取与指数保真表解析 | `scripts/extract_paper.py` | 260-DPI 图注锚定裁切 + 宽多面板自动切分 + 纯 PIL/numpy 兜底（零 `cv2`）；**`page.find_tables()` + bbox 列对齐 booktabs 表解析器 + span 级上/下标重构（完整保留 `×10⁻⁴`/`×10⁻⁶` 科学指数与分组行标签前向填充）+ 单元格逐项回查自检**（不可信表标记 `table_parse_uncertain` 而非强行输出错表）；提取 `in_text_mentions`、正文/附录边界、`result_sections`（支持跨行编号与罗马数字标题合并）与扫描页/乱码公式告警。 |
| 零丢内容与数学保真构建 | `scripts/build_deck.py` | **纯主题字体继承**（占位符省略 `<a:latin>` 继承 `+mj-lt`/`+mn-lt`，新建形状绑定 `+mn-lt`）；**零静默内容丢失**（4:3 单内容框模板遇到 `right_column_bullets` 自动动态拆为左右双栏，无独立引用条时自动渲染 `metric_strip`）；含希腊/箭头符号的公式 `<mc:Fallback>` 自动选用已装 `DejaVu Serif/Sans` 消除 LibreOffice 豆腐块；缩写安全 `_concise_caption`（不在 `Sec.`/`pp.`/`vs.` 处截断）与整 token `Source:` 预算；全要素 `≥14pt` 与行内科学上下标解析（覆盖 `e⁻E`、`e⁻_aq`、`∑_j`、`(1−u_i)_+`、`f_{-1}`、`v_ℓ`、`μ_∞`、`MoWNb_24O_66`）。 |
| 渲染态 PDF 布局审计与全链路哈希 | `scripts/render_and_record.py` | `SAL_USE_VCLPLUGIN=svp` + 隔离 `HOME` + 90s 超时 + 锁清理；PyMuPDF 渲染态 PDF 坐标审计（`>1.0 pt` 垂直碰撞、`>20 sq pt` 重叠、`<4.0 pt` 紧间距、表格撑高碰撞、越界、排除短下标碎片的 `<14pt` 审计与 `GentiumBookBasic-Bold` 缺希腊字形检测）；100-DPI 原子 PNG + `contact_sheet.png` + 全链路 SHA-256。 |
| 事实、一致性与版面硬门禁 | `scripts/check_deck.py` | **硬错门禁**：`slide_plan` 与 PPTX 内容一致性（`right_column_bullets`/`equations`/`bullets` 零静默丢失）、科学指数剥离检测（如把 `8.65×10⁻⁴` 误写为 `8.65`）、过期附录定位符检测、声明图/表缺失、渲染重叠与草稿残留；报告图表/定理绑定一致性、**主结果章节覆盖率（`section_coverage_ratio`）**、截断图注/`Source:` 检查、页内主表覆盖率与 `≥14pt` 合规。 |
| 契约组装与文档 | `scripts/assemble_result.py`、`README.md`、`references/workflow_and_qa.md`、`THIRD_PARTY_NOTICES.md`、`examples/minimal_example.md` | 原子写入 `result.json`，全契约字段自动解析，去重合并 `scanned_pages` 与 `host_font_substitution` 不确定性声明，按真实顺序记录 `change_log`。 |

### 创新点与能力边界对比

> 说明：前沿强模型通用 Agent（无 Skill）在充足时间下也能临时编写高质量定制脚本；本 Skill 的核心增量在于把**高风险易漏环节下沉为确定性、跨领域泛化、可在 20–30s 内完成闭环校验的工程基础设施**，同时明确承认其版式表达自由度低于完全手绘自由排版。

| 对比维度 | 通用 PPT 生成工具（Gamma / Marp 等） | 强模型无 Skill 通用 Agent（Base 组） | 人工学术排版流程 | 本 Skill（`paper-to-academic-ppt`） |
| :--- | :--- | :--- | :--- | :--- |
| 论文原图裁切与子图清晰度 | 无 PDF 矢量裁切，常需人工截图 | 临时写脚本，密集矢量图易卡死或分辨率不足 | 人工逐张截图耗时高 | **260-DPI 限时矢量聚类 + PIL/numpy 栅格兜底 + 宽多面板 `left`/`right` 自动切分** |
| 渲染态真实重叠与 `≥14pt` 门禁 | 无渲染后 PDF 坐标审计 | 常仅靠静态 XML 估算或单次肉眼抽查，易漏 LibreOffice 表格撑高碰撞 | 导出后手工逐页排查 | **PyMuPDF 渲染态真实 PDF 文本/表格 bbox 审计 + 智能 `≥14pt` 表格（余行自动入备注）** |
| 行内数学符号与字体保真 | 依赖手工排版或易退化为裸 `_`/`^` | 易残留裸 ASCII 上下标（如 `k_B`、`f_{-1}`）或在新建框中泄漏 `Arial`/`Calibri` | 手工逐一设置上下标与字体 | **DrawingML 原生上下标 + 复合单位不换行空格 + 纯主题字体继承 + Greek-safe 公式回退** |
| 事实核验、叙事与产物自洽 | 无证据溯源与渲染哈希同步 | 多轮改稿后易出现 PPTX/PDF/PNG 不同步、表数值漏覆盖或 900s 预算失控 | 依赖作者人工逐项核对 | **`pre/post/review` 原子自审闭环 + 指数/内容一致性/章节覆盖门禁 + 650s 预算止损** |
| 与相邻科研课题的边界 | — | — | — | **专注“已有论文 → 汇报幻灯片”交付**：深度精读笔记交由论文精读 Skill，新实验绘图交由科研绘图 Skill，论文正文润色交由写作润色 Skill；本 Skill 仅消费已有论文 PDF 并忠实呈现其既有图表与结论。 |

### 适用条件、限制与维护说明

- **适用**：英文或中文科研论文 PDF（物理化学、理论统计物理、机器学习、材料科学、医学影像等多学科双栏/单栏论文，支持公式、无边框矢量图、罗马/阿拉伯图表号、局部扫描页），支持 16:9 / 4:3 模板、深色顶栏/深色封面模板、极简双占位符模板、无模板内置版式与起始 deck 审校修订。
- **已知限制**：不执行 OCR（对加密 PDF 或 `<80` 字符扫描页如实报错/披露而不编造）；单页目前面向 1 个主视觉（图或表）设计，不支持同页并排双表+图复合排版；当 Linux 渲染宿主机缺少模板声明主题字体（如 `Avenir Next` / `Calibri`）时，可编辑 PPTX 保留原始主题字体继承，而 LibreOffice PDF/PNG 导出会由宿主机已装字体替代并在 `render_record.json` 与 `result.json -> uncertainty` 中如实披露。
- **使用与维护**：详见 [README.md](README.md)、[references/workflow_and_qa.md](references/workflow_and_qa.md) 与 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

---

## 三、好效果

以下全部数据均为**本地真实环境模拟评测与端到端实测结果**，**非官方平台分数**。运行环境：Linux 本地盘，Python 3.12.4，`python-pptx` 1.0.2，`PyMuPDF` 1.27.2.2，`Pillow` 12.3.0，`numpy` 1.26.4，`pandoc` 3.1.3，`LibreOffice` 24.2.7.2（`SAL_USE_VCLPLUGIN=svp`），`pdftoppm`/`pdffonts` 24.02.0。

### 1. 三轮本地模拟评测：Skill vs 无 Skill Base 组（成对盲评演进）

> 评测口径：本地模拟评测机在 3 类代表场景（物理化学 16:9 多占位符模板、理论物理 4:3 极简模板+扫描页、机器学习 16:9 起始稿审校修订）各跑 2 次主模型（共 6 次/轮）及弱模型稳健性对照，由独立评审模型（`gemini-4-neon-high`）按五维度执行 X/Y 盲评（满分 100，通过线 85.0）。

| 轮次 | 主模型 Skill 均分 | 主模型 Base 均分（成对） | 相对 Base 增益 (Δ) | 硬伤 P0 数 | Unknown 数 | 单次胜率 / 案例 `pass^k` | 弱模型 Skill vs Base（单列） | 关键迭代与剩余边界 |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **R1** | 62.93 | 45.46 | +17.47 | 39 | 3 | 4/6 (66.7%) / 1/3 (33.3%) | — | 暴露稠密矢量 `O(N²)` 卡死、900s 超时、`idx=10` 占位符错绑与起始稿页序倒置 |
| **R2** | 83.74 | 61.67 | +22.07 | 3 | 0 | 2/6 (33.3%) / 1/3 (33.3%) | 60.13 vs 65.40 | 两阶段原子化 + 限时裁切将 P0 压至 3；暴露表格撑高渲染碰撞与硬编码缺陷词 |
| **R3** | **86.93** | 58.57 | **+28.36** | **0** | **0** | **5/6 (83.3%) / 2/3 (66.7%)** | 60.87 vs 64.23（case-1 +12.90；case-2/3 弱模型漂移） | **主模型过 85 线且 0 P0 / 0 Unknown**（case-1: 86.55 vs 53.55；case-2: 89.45 vs 57.50；case-3: 84.80 vs 64.65）；弱模型因 `fig_id`/顶层 `table` 键漂移导致 0 图 0 表，已在最新轮次根治 |

### 2. 五场景端到端实测（3 基准 + 2 篇跨学科 arXiv 论文 × 跨模板随机组合）

在 R3 基础上完成本轮针对性修复（主题字体纯继承、全要素含 `Source:` `≥14pt`、`>1.0 pt` 重叠 + `<4.0 pt` 紧间距审计、Unicode/化学式数学解析、原生表提取与零编辑可直渲初稿），并在 5 个场景（含 2 篇跨学科 arXiv 论文交叉配对不同纵横比模板：**材料科学 `arXiv:2505.10549` × 4:3 极简模板**、**医学影像 `arXiv:2612.11265` × 16:9 多占位符模板**）实测结果如下：

| 实测指标（正常 SKILL.md 流程，`pipeline.py post --strict`） | 场景 1（16:9 模板） | 场景 2（4:3 + 扫描页） | 场景 3（起始稿修订） | 泛化 A（材料科学 × 4:3） | 泛化 B（医学影像 × 16:9） |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `post` 原子构建+渲染+校验耗时 / 页数 | 16.6s / 8 页 | 12.0s / 8 页 | 10.7s / 6 页 | 10.9s / 7 页 | 12.8s / 8 页 |
| `check_deck --strict` / `result.json` 状态 | **`pass` / `completed`** | **`pass` / `completed`** | **`pass` / `completed`** | **`pass` / `completed`** | **`pass` / `completed`** |
| **渲染态 PDF 重叠（`>1pt`）/ 紧间距（`<4pt`）** | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** |
| **渲染态 `<14pt` 元素（含 `Source:`）/ 豆腐块** | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** |
| **残留裸 ASCII 数学（含 `v_ℓ`/`μ_∞`/`s_{e,H2}`/`∇^2`/`MoWNb_24O_66`）** | **0** | **0** | **0** | **0** | **0** |
| **原生可编辑表页数 / 独立内容版式数 / 低要点页（`<2`）** | **1 / 3 / 0** | **2 / 3 / 0** | **1 / 4 / 0** | **1 / 3 / 0** | **2 / 4 / 0** |
| **页内主表覆盖率 / 含备注总覆盖率** | 71.8% / **87.2%** | 47.1% / 64.7% | **69.2%** / 69.2% | 50.0% / 50.0% | 30.9% / 34.6%\* |
| **最低图片有效 PPI / 硬编码替代字体覆写** | **318.3** / **无** | **218.9** / **无** | **188.2** / **无** | **340.1** / **无** | **232.5** / **无** |
| **`render_record.json` 哈希完备（输入 / 逐张 PNG）** | **2 / 8** | **2 / 8** | **3 / 6** | **2 / 7** | **2 / 8** |

> \* 泛化 B 论文含 23 张正文与附录表（`Table 1–2` + `Table S1–S21`），主结果表 `Table 1`（Zero-Shot vs In-Domain Adapted）与 `Table 2`（选择性组件微调）核心对比均已作为原生可编辑表格完整呈现于第 6–7 页。场景 1 与泛化 B 保留模板原始主题字体 `Avenir Next / Calibri` 继承（PPTX 零 `Carlito` 硬编码），缺失字体及 LibreOffice 渲染替代已如实记录于 `render_record.json` 与 `result.json -> uncertainty`。

### 3. 核心机制消融与弱模型真实自测（本地实测，非官方平台分）

1. **零编辑初稿事实正确性与稳健性消融（5 场景）**：在 5 个场景（3 基准 + 2 篇跨学科 arXiv 泛化案例）上执行 `pipeline.py pre --force-skeleton` 后**对 `slide_plan.json` 做零修改**直接运行 `pipeline.py post --strict` 与 `pipeline.py review`，全部 **5/5 通过且零事实/一致性硬错**：

| 零编辑直出指标（`pre` → 0 编辑 → `post --strict` → `review`） | 场景 1 | 场景 2 | 场景 3 | 泛化 A（×4:3） | 泛化 B（×16:9） |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `--strict` 硬错 / 内容丢失 / 指数剥离 / 过期附录定位 | **0 / 0 / 0 / 0** | **0 / 0 / 0 / 0** | **0 / 0 / 0 / 0** | **0 / 0 / 0 / 0** | **0 / 0 / 0 / 0** |
| 图表定理绑定告警 / 未核验数字 / `review` 红标项 | **0 / 0 / 0** | **0 / 0 / 0** | **0 / 0 / 0** | **0 / 0 / 0** | **0 / 0 / 0** |
| 渲染态重叠 / `<14pt` 元素 / PDF 豆腐块 / 原生表数 | **0 / 0 / 0 / 1** | **0 / 0 / 0 / 2** | **0 / 0 / 0 / 1** | **0 / 0 / 0 / 1** | **0 / 0 / 0 / 1** |
| 主结果章节覆盖率（零编辑骨架下限） | 68.4% | **100.0%** | 77.8% | **100.0%** | 64.3% |

2. **弱模型（`gemini-4-hydrogen-low`）三场景端到端真实自测对比（R4 vs 最新轮）**：引入指数保真表解析、`digest.md` 核验表与章节清单、零静默内容丢失与 `pipeline.py review` 强制自审循环后，使用同一弱模型在 3 个基准场景上端到端实测对比如下：

| 弱模型实测指标（`gemini-4-hydrogen-low`） | 场景 1（R4 → 最新） | 场景 2（R4 → 最新） | 场景 3（R4 → 最新） |
| :--- | :---: | :---: | :---: |
| 运行耗时（900s 预算，是否执行 `review` 修正） | 117–160s → **252s（执行 `review`）** | 104–114s → **230s（执行 `review`）** | 89–92s → **229s（执行 `review`）** |
| `--strict` 硬错 / 告警数 | 0 / 3–5 → **0 / 3** | 0 / 3 → **0 / 2**（消除 4 处误报后） | 0 / 1–2 → **0 / 0** |
| 事实硬伤（错表/剥离指数/错绑图/丢双栏/漏实验块） | 5 处 P0（错序/反转） → **0** | 4 处 P0（丢 5 页右栏/剥离 `10⁻⁴`） → **0** | 4 处 P0（漏 Anthropic-HH/编造数/错绑图） → **0** |
| 主结果章节覆盖率 / 页内主表覆盖率 | — / 66.7–71.8% → **84.2% / 79.2%**（2 表） | — / 44.1–47.1% → **100.0% / 43.5%**（2 表） | — / 38.5–69.2% → **100.0% / 91.7%**（1 表） |
| 下半页大片空白页 / 渲染重叠 / `<14pt` 元素 | 0–1 / 0 / 0 → **0 / 0 / 0** | 0–3 / 0 / 0–1 → **0 / 0 / 0** | 0 / 0 / 0 → **0 / 0 / 0** |

3. **异常输入诚实降级**：AES-256 加密 PDF 返回 `encrypted_pdf`（非零退出、不编造）；`.potx` 自动转为可编辑 `.pptx`；局部扫描页（场景 2 第 8 页）自动检出并去重传递至 `result.json -> uncertainty`。
