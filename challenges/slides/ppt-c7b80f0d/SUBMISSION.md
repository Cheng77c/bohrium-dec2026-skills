# 论文转学术 PPT Skill 提交说明

## 一、好任务

把一篇科研论文转化为可用于组会、研讨会或学术报告的 PPT，本质上不是“按章节切块搬运段落”，而是**面向听众、时长、页数与模板约束的证据锚定重写**。

在真实科研与自动执行环境中，通用 PPT 工具或无 Skill 的通用 Agent 常暴露六类导致无法直接上台交付的顽疾：

1. **视觉对比度与版面失真**：自绘强调条或卡片继承主题默认浅色文字导致浅底白字不可读（对比度 `< 4.5:1`）；图片、正文、表格与表注在 LibreOffice 渲染后出现真实坐标遮挡重叠；字号跌破 14pt；
2. **静默截断与公式损毁**：固定字符上限静默切出省略号（`…`/`...`）、括号不配对或半句话；公式抽取或渲染丢失 `inf`/`sup`/`∑` 等关键算子及下标项，或残留裸 ASCII 上下标与退化单位；
3. **证据断裂与主线空洞**：标题停留在“Method / Results”而非可讲结论（Action Title），引用不存在的图/表编号，混淆示意图与实验数据，或漏覆盖论文核心实验章节与主表数值；
4. **类型漂移导致终审失败**：模型在编辑补丁中将列表字段写成字符串或枚举大小写/近义漂移，导致严格 schema 校验首次失败并反复重试；
5. **预算失控与响应超长**：反复读源码、翻大 JSON、单次回复重写整份 `slide_plan` 导致超出单次响应 token 上限（16384）或 64 次请求 / 900s 预算，甚至产生半写不同步产物；
6. **缺依赖崩溃与路径泄漏**：宿主机缺少 `pandoc`、`PyMuPDF`（`fitz`）或 `jsonschema` 等可选依赖时直接异常退出，或在 `result.json` 中写入宿主机路径而非平台路径 `/app/output/...`。

本课题围绕“**可讲、可核验、可编辑、可复现、准时交付**”五项标准，解决高频日常科研论文汇报的端到端交付问题。

---

## 二、好作品

本作品实现为**两命令原子化、证据锚定的学术 PPT 生成与修订 Skill**（`paper-to-academic-ppt`），仅依赖基础 Shell 命令与文件读写工具，采用 **`run → edits.json → finalize`** 闭环：确定性脚本包办探测、抽取、表结构与科学指数还原、模板继承构建、渲染与多维硬门禁审计及原子提交；模型只需阅读 `<= 4 KB` 的 `work/edit_brief.md`，输出一份精简的 `work/edits.json`（目标 `<= 6 KB`）完成动作标题、叙事提炼与非重复讲稿润色。

### 架构与执行流程图

```mermaid
flowchart LR
    IN["/input (PDF + case.json + task.md + 可选模板/起始稿)"] --> RUN["pipeline.py run\n(环境探测 + 论文图表/表/公式抽取\n+ 骨架生成 + 确定性自修 + 首次原子构建/渲染/校验)"]
    RUN --> BRIEF["work/edit_brief.md (<= 4 KB)\n(基线指标 + 逐页摘要 + 待修项 + 字段类型与最小示例)"]
    BRIEF --> LLM["模型单轮精简润色\n仅写需改字段 work/edits.json (<= 6 KB)"]
    LLM --> FIN["pipeline.py finalize (原子事务)"]
    FIN --> AE["apply_edits.py\n(宽容列表/对象/枚举归一化 + 安全合并\n保留已核验图表与起始稿操作)"]
    AE --> BD["build_deck.py\n(显式 >=4.5:1 对比度 + 零静默截断\n+ 通用 cmap 缺字回退 + 完整公式算子保真)"]
    BD --> RR["render_and_record.py\n(SAL_USE_VCLPLUGIN=svp 单次 PDF + PNG + contact_sheet\n+ 图文/表注重叠 + WCAG 对比度 + 通用 cmap 豆腐块审计)"]
    RR --> CK["check_deck.py --strict\n(硬错门禁: 对比度/截断/图文表重叠/公式符号数\n+ 内容一致性/指数剥离/章节覆盖)"]
    CK --> ASM["assemble_result.py\n(原子提交 /app/output/result.json\n统一平台路径 + 如实披露缺依赖/扫描页)"]
    ASM --> FC["work/final_check.md (<= 1 KB)\nSTATUS: PASS -> 直接交付"]
```

### 核心模块与工程设计

| 模块 | 路径 | 核心职责 |
| :--- | :--- | :--- |
| 执行协议 | `SKILL.md` | 固定 6 步 `run → edits.json → finalize` 流程；仅使用基础 Shell 与文件读写；明确要求简短回复、`edits.json <= 6 KB`（禁止重写整份 `slide_plan`），列出全部可编辑字段类型与最小示例。 |
| 两命令原子编排 | `scripts/pipeline.py` | `run`（探测→抽取→零占位符骨架→确定性自修→暂存目录原子提交→最多 2 轮快速渲染驱动自修→生成 `<= 4 KB` `edit_brief.md`）与 `finalize`（宽容合并 `edits.json`→原子重建/渲染/校验/发布→生成 `<= 1 KB` `final_check.md`），含 650s/780s 预算止损保护。 |
| 宽容合并与自修引擎 | `scripts/apply_edits.py` | 对全部列表字段执行宽容归一化（`str → [str]`、单对象 → `[对象]`、`None → []`），对角色/版式/证据类型/归属枚举执行大小写与近义映射（不可映射时降级并写警告，不因类型漂移失败）；提供自动重叠重排、截断修复与章节补全。 |
| 通用字体/对比度/文本工具 | `scripts/common.py` | 纯标准库 TrueType/OpenType `cmap` 解析与 `fc-match` 通用缺字回退链（零特定字体硬编码）；WCAG 2.1 对比度计算；完整句裁剪（`trim_complete_text`）与截断缺陷检测；公式符号分词器；平台路径归一化（`/app/output/...`、`/input/...`）。 |
| 环境发现与论文抽取 | `scripts/env_and_case.py`、`scripts/extract_paper.py` | 自适应解析 `case.json`/`task.md`/`.potx`/起始稿；领域无关标题过滤器（基于长度、数学符号密度、单位后缀与句法结构，零论文专有词）；260-DPI 图注裁切与多面板切分；bbox 列对齐表解析与指数还原；安全分句（避免在 `Sec.`/`Rev.` 等缩写及括号内误切）与参考文献页边界隔离。 |
| 模板保真构建 | `scripts/build_deck.py` | 所有自绘形状、`metric_strip` 卡片、文本框、图注与 `Source:` 均按背景色显式设置高对比度前景色（`>= 4.5:1`）；`metric_strip` 与图注按行数动态分配高度，禁止 `…` 静默截断；按 LibreOffice 安全余量分配图文上下高度避免图片遮挡文字；完整转换 `\inf`/`\sup`/`\min`/`\max`/`\sum`/`\int` 等算子并结合 `cmap` 精确路由缺失字形。 |
| 渲染态审计与校验 | `scripts/render_and_record.py`、`scripts/check_deck.py` | 渲染后逐页审计：WCAG 文本-填充/像素对比度（`< 4.5:1` 硬错）、图片-文字/图片-表格/文字-文字/表格-表注重叠（硬错）、省略号/括号不配对/半句截断（硬错）、渲染态公式符号数量与关键算子比对（硬错）、通用全字体 `cmap` 缺字审计与 `>= 14pt` 门禁。 |
| 契约组装与参考文档 | `scripts/assemble_result.py`、`README.md`、`references/workflow_and_qa.md`、`examples/minimal_example.md` | 原子写入 `/app/output/result.json`，全部输出路径映射为 `/app/output/...` 与 `/input/...`（杜绝宿主机路径）；缺失 `pandoc`、`fitz`、`jsonschema` 时自动降级并在 `limits`/`uncertainty` 中如实披露。 |

### 适用条件与已知限制

- **适用**：中英文双栏/单栏科研论文 PDF（含矢量/栅格图、数据表、数学公式与局部扫描页），支持 16:9 / 4:3 模板、深色/浅色主题封面、无模板内置版式与起始 deck 原位审校修订。
- **已知限制**：不执行 OCR（加密 PDF 或 `< 80` 字符扫描页如实披露而不编造）；单页面向 1 个主视觉（图或表）+ 可选公式卡与底部指标条设计；无 `PyMuPDF`（`fitz`）时自动降级到 `pdfplumber`/`pypdf`/`pdftotext` + `pdftoppm`，不生成裁切图并以 `status: "partial"` 如实说明。

---

## 三、好效果

以下全部数据均为**本轮真实本地实测结果**（仅在移除评测参考文件后的脱敏案例副本上运行，**不含任何评审分数**）。运行环境：Linux，Python 3.12.4，`python-pptx`、`PyMuPDF`、`Pillow`、`numpy`、`lxml`、`pandoc`、`LibreOffice`（`SAL_USE_VCLPLUGIN=svp`）、`pdftoppm`/`pdffonts`/`fc-match`。

### 1. 静态检查、单元测试与提交包校验

| 检查项 | 执行命令 | 实测结果 |
| :--- | :--- | :--- |
| 全脚本未定义名与静态检查 | `python3 -m pyflakes submission/scripts/*.py && python3 -m py_compile submission/scripts/*.py` | **0 错误、0 告警**（全部 9 个脚本通过） |
| 宽容归一化与质量门禁单元测试 | `pytest -v dev/tests/` | **13/13 PASS**（覆盖列表/对象/枚举归一化、WCAG 对比度、禁截断、`inf`/`sup` 公式分词、通用标题过滤、`cmap` 一致性、平台路径重写） |
| 提交包规范校验 | `python3 check_package.py submission` | **PASS**（0 错误） |

### 2. 三类脱敏场景零编辑骨架（`pipeline.py run`）与 `finalize` 端到端实测

在不做任何人工或模型编辑的零修改骨架（仅运行 `pipeline.py run`）下，3 类场景全部实现 **0 硬错、0 对比度缺陷、0 截断、0 图文/表注重叠、0 豆腐块、0 宿主机路径泄漏**，并在全部 23 页渲染 PNG 上逐页验证 `#EEF4FC` 卡片均包含高对比深色可读文字：

| 实测指标（本轮真实运行） | 场景 1（16:9 模板，`run` 零编辑） | 场景 2（4:3 模板+扫描页，`run` 零编辑） | 场景 3（起始稿修订，`run` 零编辑） | 场景 3（宽容 `edits.json` + `inf`/`sup` 公式 → `finalize`） |
| :--- | :---: | :---: | :---: | :---: |
| 运行耗时 / 最终页数 / 渲染 PNG 数 | 115.5s / 8 页 / 8 张 | 85.3s / 9 页 / 9 张 | 82.6s / 6 页 / 6 张 | 59.3s / 6 页 / 6 张 |
| `result.json` 状态 / `validation` 状态 | **`completed` / `pass`** | **`completed` / `pass`** | **`completed` / `pass`** | **`completed` / `pass`** |
| 硬错数 (`hard_errors`) | **0** | **0** | **0** | **0** |
| 对比度 `< 4.5:1` (`cr_err`) | **0** | **0** | **0** | **0** |
| 截断/括号不配对/半句 (`trunc`) | **0** | **0** | **0** | **0** |
| 图文/表注/文字重叠 (`ov` / `img_ov`) | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** |
| 公式符号丢失 (`formula_err`) / 豆腐块 (`tofu`) | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** |
| `< 14pt` 元素 (`sub14`) / 底部大留白 (`bws`) | **0 / 0** | **0 / 0** | **0 / 0** | **0 / 0** |
| 主章节覆盖率 (`sec_cov`) / `edit_brief.md` 大小 | 0.895 / 3,771 B | **1.000** / 3,613 B | **1.000** / 2,975 B | **1.000** / `final_check.md` 574 B |
| `result.json` 平台路径 (`/app/output/...`) / 宿主机路径泄漏 | **是 / 无** | **是 / 无** | **是 / 无** | **是 / 无** |

### 3. 缺依赖优雅降级实测（`run` + `finalize` 全流程）

在场景 3 上分别模拟移除 `pandoc`、屏蔽 `fitz`（PyMuPDF）、屏蔽 `jsonschema` 运行完整 `pipeline.py run` + `edits.json` + `pipeline.py finalize`，全部 **不崩溃、产物自洽、`result.json` 字段完整且无宿主机路径**：

| 降级测试场景 | 模拟方式 | `run` + `finalize` 是否崩溃 | `result.json` 状态 | `output/` 交付物 | `result.json` 降级披露与路径核验 |
| :--- | :--- | :---: | :---: | :---: | :--- |
| **无 `pandoc`** | `PATH` 移除 `pandoc` | 否（0 硬错） | `completed` | PPTX + PDF + 6 PNG | `uncertainty` 披露降级至 DrawingML Unicode 公式渲染；路径全为 `/app/output/...` |
| **无 `fitz` (`PyMuPDF`)** | `PYTHONPATH` 注入阻断 `fitz` | 否 | `partial` | PPTX + PDF + 5 PNG | `limits` 与 `uncertainty` 如实披露降级为备选抽取器（无裁切图、跳过 PyMuPDF 渲染审计）；路径全为 `/app/output/...` |
| **无 `jsonschema`** | `PYTHONPATH` 注入阻断 `jsonschema` | 否（0 硬错） | `completed` | PPTX + PDF + 6 PNG | `uncertainty` 披露降级至标准库结构校验；路径全为 `/app/output/...` |
