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

本作品实现为**两阶段原子化、证据锚定的学术 PPT 生成与修订 Skill**（`paper-to-academic-ppt`），核心设计哲学是：**确定性脚本承担抽取、裁切、占位符保护、渲染、多维校验与契约装配；模型专注动作标题、叙事取舍与原文引证；`pre` / `post` 两步原子化执行保证任何时刻磁盘产物自洽**。

### 架构与执行流程图

```mermaid
flowchart LR
    IN["/input (PDF + case.json + task.md + 模板/起始稿)"] --> PRE["pipeline.py pre\n(探测+限时抽取+矢量/栅格裁切)"]
    PRE --> DIG["work/digest.md (<=6 KB)\n+ slide_plan.json 骨架\n+ checkpoint result.json"]
    DIG --> LLM["模型填写 slide_plan.json\n(动作标题 + 原文引文 + 精确Unicode单位 + 非重复备注)"]
    LLM --> POST["pipeline.py post (原子事务)"]
    POST --> B["build_deck.py\n(类型/面积占位符保护 + 纵横比排版\n+ OMML公式 + 页序同步 + 构建后断言)"]
    B --> R["render_and_record.py\n(SAL_USE_VCLPLUGIN=svp 单次PDF\n+ 100-DPI 原子PNG + contact_sheet + 字体/像素审计)"]
    R --> C["check_deck.py\n(硬错门禁: 溢出/重叠/草稿残留/页序\n+ 表格数值/Unicode单位/专有名词/PPI/豆腐块)"]
    C --> A["assemble_result.py\n(原子写 result.json + 全契约映射\n+ 自动传递扫描页/字体等 uncertainty)"]
    A --> QA{"elapsed < 600s ?"}
    QA -- "是 (最多1轮)" --> CS["目检 contact_sheet.png\n修正 slide_plan.json"]
    CS --> POST
    QA -- "否 / 0错0警" --> DONE["交付 /output"]
```

### 输入 / 输出契约与核心模块

- **输入**：`/input/` 下的论文 PDF、`case.json`（任意嵌套字段名自适应解析）、`task.md`，以及可选 `.pptx`/`.potx` 模板或待修订起始 deck（自动过滤评测参考文件如 `expected.md`）。
- **核心输出**：`/app/output/` 下的 `presentation.pptx`、`presentation.pdf`、`previews/slide_01..NN.png`、`previews/contact_sheet.png`、`evidence_map.json/csv`、`render_record.json`、`validation_report.json` 与完全映射 `output_contract` 且无空字段的 `result.json`（含 `requirements_coverage`、`uncertainty` 与 `"原问题 → 处理方式"` `change_log`）。

| 模块 | 路径 | 核心职责 |
| :--- | :--- | :--- |
| 一屏执行清单 | `SKILL.md`（40 行） | 5 步精简规程、动作标题与叙事顺序（主实验图先于汇总表、独立局限页、标题引用公式必须上页）、`≥14pt` 可读底线、子图裁切与 600s 预算止损规则。 |
| 两阶段原子编排 | `scripts/pipeline.py` | `pre`（探测+抽取+`<=6 KB` 摘要含主表关键数值与子图标记+预填骨架+checkpoint `result.json`）与 `post`（构建→渲染→渲染态 PDF 审计→校验→组装原子同步）。 |
| 环境与题面发现 | `scripts/env_and_case.py` | `SAL_USE_VCLPLUGIN=svp` 探测工具与字体；自适应解析 `case.json`/`task.md` 生成 `task_requirements`；动态检测起始稿草稿/占位形状名（零硬编码）；`.potx` 自动转换；过滤评审参考文件。 |
| 高清抽取与子图裁切 | `scripts/extract_paper.py` | 260-DPI 图注锚定裁切 + 宽多面板图（`ar≥1.95`）自动垂直留白缝 `left`/`right` 子图切分；稠密矢量字节阈值/单页 4s 超时保护 + 纯 PIL/numpy 掩码连通域兜底（零 `cv2`）；提取 `key_results_checklist`（主表数值清单、公式号、数据图）、罗马/阿拉伯图表号、扫描页（`<80` 字符）与 Unicode 单位清单。 |
| 模板构建、数学排版与智能表格 | `scripts/build_deck.py` | 行内科学上下标解析器（将 `_`/`^` 与 LaTeX 符号转为原生 DrawingML `<a:rPr baseline="-25000"/"30000"/>` 并在复合单位插入不换行空格，确保下标 `-1` 不误作上标逆号）；全要素 `≥14pt` 底线（正文、表格、图注、指标条、公式卡均 `≥14pt`，仅 `Source:` 行 `≥12pt`）；智能表格列宽优化与超长尾行自动转入演讲备注；模板已装字体解析（幻灯片 XML 零 `Arial`/`Calibri` 泄漏）；基于母版/版式背景亮度的深色顶栏自动高对比白字；封面去重且不泄露 `audience` 配置串；`pandoc` 原生 OMML（`<mc:AlternateContent>` + 格式化 `<mc:Fallback>`）；起始稿 run 级原地改稿、页序重排与动态引用断言。 |
| 渲染态 PDF 布局审计与拼版 | `scripts/render_and_record.py` | `SAL_USE_VCLPLUGIN=svp` + 隔离 `HOME` + 90s 超时 + 锁清理；基于 PyMuPDF 对 LibreOffice 导出 PDF 执行**渲染态真实布局审计**（提取真实文本块/行 bbox 与表格填充区，检出表格撑高引发的真实重叠 `>60 sq pt`、越界与 `<14pt` 文本）；100-DPI 原子 PNG + 3 列 `contact_sheet.png` + `pdffonts`/豆腐块审计。 |
| 多维确定性校验 | `scripts/check_deck.py` | 融合渲染态 PDF 真实重叠/越界为阻断硬错；全要素（含表格单元格、图注、指标条与公式回退）`≥14pt` 检查；**裸 ASCII 数学符号 lint（`_`/`^`）**；**`key_result_coverage`**（标题/主张引用公式与图表上页一致性 + 主结果表关键数值覆盖率）；通用草稿残留与动态 `evidence_index` 引用核验；幻灯片 XML 字体泄漏检查、有效 PPI、标题对齐与备注重合度（≤0.55）。 |
| 契约组装与文档 | `scripts/assemble_result.py`、`README.md`、`references/workflow_and_qa.md`、`THIRD_PARTY_NOTICES.md`、`examples/minimal_example.md` | 原子写入 `result.json`，按字段名与描述自动解析任意 `output_contract`，自动将 `pre` 阶段扫描页/缺失字体等异常写入 `uncertainty`，并附完整使用说明、限制、维护方式与开源归属。 |

### 创新点与能力边界对比

> 说明：前沿强模型通用 Agent（无 Skill）在充足时间下也能临时编写高质量定制脚本；本 Skill 的核心增量在于把**高风险易漏环节下沉为确定性、跨领域泛化、可在 20–30s 内完成闭环校验的工程基础设施**，同时明确承认其版式表达自由度低于完全手绘自由排版。

| 对比维度 | 通用 PPT 生成工具（Gamma / Marp 等） | 强模型无 Skill 通用 Agent（Base 组） | 人工学术排版流程 | 本 Skill（`paper-to-academic-ppt`） |
| :--- | :--- | :--- | :--- | :--- |
| 论文原图裁切与子图清晰度 | 无 PDF 矢量裁切，常需人工截图 | 临时写脚本，密集矢量图易卡死或分辨率不足 | 人工逐张截图耗时高 | **260-DPI 限时矢量聚类 + PIL/numpy 栅格兜底 + 宽多面板 `left`/`right` 自动切分** |
| 渲染态真实重叠与 `≥14pt` 门禁 | 无渲染后 PDF 坐标审计 | 常仅靠静态 XML 估算或单次肉眼抽查，易漏 LibreOffice 表格撑高碰撞 | 导出后手工逐页排查 | **PyMuPDF 渲染态真实 PDF 文本/表格 bbox 审计 + 智能 `≥14pt` 表格（余行自动入备注）** |
| 行内数学符号与字体保真 | 依赖手工排版或易退化为裸 `_`/`^` | 易残留裸 ASCII 上下标（如 `k_B`、`f_{-1}`）或在新建框中泄漏 `Arial`/`Calibri` | 手工逐一设置上下标与字体 | **DrawingML 原生上下标 + 复合单位不换行空格 + 模板已装字体解析 + 深色顶栏亮度自适应** |
| 事实核验、叙事与产物自洽 | 无证据溯源与渲染哈希同步 | 多轮改稿后易出现 PPTX/PDF/PNG 不同步、表数值漏覆盖或 900s 预算失控 | 依赖作者人工逐项核对 | **`pre/post` 原子同步 + `key_result_coverage`（引用一致性+主表覆盖率）+ 600s 预算止损** |
| 与相邻科研课题的边界 | — | — | — | **专注“已有论文 → 汇报幻灯片”交付**：深度精读笔记交由论文精读 Skill，新实验绘图交由科研绘图 Skill，论文正文润色交由写作润色 Skill；本 Skill 仅消费已有论文 PDF 并忠实呈现其既有图表与结论。 |

### 适用条件、限制与维护说明

- **适用**：英文或中文科研论文 PDF（物理化学、理论统计物理、机器学习、材料科学、医学影像等多学科双栏/单栏论文，支持公式、无边框矢量图、罗马/阿拉伯图表号、局部扫描页），支持 16:9 / 4:3 模板、深色顶栏/深色封面模板、极简双占位符模板、无模板内置版式与起始 deck 审校修订。
- **已知限制**：不执行 OCR（对加密 PDF 或 `<80` 字符扫描页如实报错/披露而不编造）；单页目前面向 1 个主视觉（图或表）设计，不支持同页并排双表+图复合排版；当宿主机缺少模板声明字体时，会自动映射到已装度量兼容字体并记录在 `build_report.json -> font_mapping` 与 `result.json -> uncertainty`。
- **使用与维护**：详见 [README.md](README.md)、[references/workflow_and_qa.md](references/workflow_and_qa.md) 与 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

---

## 三、好效果

以下数据均为本地真实环境端到端实测结果（含 3 个基准场景与 **2 篇全新跨学科 arXiv 泛化论文**），**非官方评测基准分数**。

### 1. 五场景全链路实测（3 基准 + 2 全新跨学科 arXiv 泛化论文，`pipeline.py pre` + `pipeline.py post --strict`）

运行环境：Linux 本地盘，Python 3.12.4，`python-pptx` 1.0.2，`PyMuPDF` 1.27.2.2，`Pillow` 12.3.0，`numpy` 1.26.4，`pandoc` 3.1.3，`LibreOffice` 24.2.7.2（`SAL_USE_VCLPLUGIN=svp`），`pdftoppm`/`pdffonts` 24.02.0。

测试覆盖：
- **场景 1（16:9 多占位符模板，≤ 8 页，12 分钟）**：23 页高密度矢量图物理化学论文（11 图 4 表），模板含窄条引用占位符冲突与容器未装字体。
- **场景 2（4:3 极简 2 占位符模板 + 局部扫描页，≤ 9 页，15 分钟）**：17 页公式密集理论统计物理论文（罗马数字 `TABLE I–VI`，含单页扫描无文本层）。
- **场景 3（16:9 深色顶栏起始 deck 审校修订，≤ 6 页，8 分钟）**：27 页机器学习论文 + 含多类草稿缺陷的 5 页起始稿（动态检出草稿形状与不实引用，无任何硬编码）。
- **泛化 A（全新材料科学论文 `arXiv:2505.10549` + 16:9 多占位符模板，≤ 8 页，10 分钟）**：30 页 DFT 高通量筛选 + XRD/电化学验证电池材料论文（化学式上下标密集，7 图 1 表）。
- **泛化 B（全新医学影像论文 `arXiv:2612.11265` + 16:9 深色顶栏无起始稿模板，≤ 7 页，8 分钟）**：44 页 25 MB CT/MRI 医学分割基准论文（15 图 23 表，启用宽图 `subpanel: "left"` 子图切分与深色顶栏自动高对比白字）。

| 实测指标 | 场景 1（16:9 模板） | 场景 2（4:3 + 扫描页） | 场景 3（起始稿修订） | 泛化 A（材料科学 arXiv） | 泛化 B（医学影像 arXiv） |
| :--- | :---: | :---: | :---: | :---: | :---: |
| `pre` / `post` / **总脚本耗时** | 9.83s / 17.78s / **27.61s** | 5.67s / 13.36s / **19.03s** | 6.04s / 12.62s / **18.66s** | 7.52s / 14.73s / **22.25s** | 14.44s / 12.45s / **26.89s** |
| `check_deck --strict`（硬错 / 警告） | **`pass`（0 / 2）** | **`pass`（0 / 1）** | **`pass`（0 / 0）** | **`pass`（0 / 1）** | **`pass`（0 / 0）** |
| **渲染态 PDF 真实重叠数** | **0** | **0** | **0** | **0** | **0** |
| **渲染态 `<14pt` 可读元素数 / PPTX 过小字号页** | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** |
| **残留裸 ASCII 数学符号（`_`/`^`）** | **0** | **0** | **0** | **0** | **0** |
| **标题/主张引用上页缺口（`claim_ref_gaps`）** | **0** | **0** | **0** | **0** | **0** |
| **主表关键数值覆盖率（`key_result_coverage`）** | **36/39（92.3%）** | **21/34（61.8%）** | **9/13（69.2%）** | **7/10（70.0%）** | **30/81（37.0%）**\*\* |
| **最低图片有效 PPI** | **282.6** | **218.9** | **166.4** | **189.1** | **137.8** |
| **幻灯片 XML `Arial`/`Calibri` 泄漏 / 解析字体** | **无** / `Carlito` | **无** / `DejaVu Serif` | **无** / `DejaVu Sans` | **无** / `Carlito` | **无** / `DejaVu Sans` |
| `result.json` 状态 / 契约空字段数 / 豆腐块 | `completed` / **0** / **0** | `completed` / **0** / **0** | `completed` / **0** / **0** | `completed` / **0** / **0** | `completed` / **0** / **0** |

> \* 场景 1 与泛化 A 的主机缺字警告来自所用 16:9 模板声明了容器未安装字体（已自动映射至已装度量兼容字体 `Carlito` 并写入 `result.json -> uncertainty`）；全部 5 份 `contact_sheet.png` 已逐页目检确认无重叠、深色顶栏白字清晰、下标与上标排版正确（含下标 `-1` 未误作上标）。  
> \*\* 泛化 B 论文共含 23 张附录表（`Table 1–2` + `Table S1–S21`），主结果表 `Table 1` 全部 6 个模型及 `Table 2` 选择性微调关键数据已完整覆盖于幻灯片与备注。

### 2. 专项回归与异常场景实测

- **渲染态 PDF 审计防漏检验证**：在表格撑高与 4:3 窄列溢出的真实构造中，PyMuPDF 渲染态布局审计准确捕获了静态 XML 遗漏的真实文字/表格碰撞，并驱动布局引擎自动留白、调整列宽与尾行转备注，最终 5 场景全部实现 **0 渲染态重叠**。
- **跨模板深色背景对比度验证**：在无起始稿的深色顶栏/深色封面模板上（泛化 B），自动检测母版/版式背景亮度并切换纯白标题文字，避免暗底暗字。
- **异常输入诚实降级**：AES-256 加密 PDF 准确返回 `encrypted_pdf`（非零退出、不编造）；`.potx` 模板自动转换为可编辑 `.pptx`；局部扫描页（场景 2 第 8 页）自动检出并传递至 `result.json -> uncertainty`。
