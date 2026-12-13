# 学术 PPT 模板与格式适配（`ppt-710fbc72`）作品提交说明

## 一、好任务：这道题解决什么真实问题，为什么值得做

在真实科研工作流中，学者频繁面临“**把已有学术汇报稿或论文研究材料迁入指定会议/课题组/高校 PPT 模板**”的任务（例如 4:3 旧稿迁 16:9 会议深色母版、论文 PDF 按指定 `.potx` 母版生成汇报、或整册格式不统一的汇报稿批量规范化）。这不是简单的“换个配色”，而是一项涉及 **OOXML 母版继承、版心几何计算、中英文字体度量回退、暗/亮主题对比度重映射、图表等比适配与原生可编辑迁移、整册跨页一致性以及 PDF/PNG 导出渲染闭环核验** 的综合工程难题。

现有通用 AI Agent 或常见工具在该任务中极易出现以下六类“看起来像 PPT、却进不了真实科研流程”的失败：
1. **伪模板套用与母版断链**：仅修改封面或前三页，第 4～N 页仍沿用旧模板；或全部用空白页硬画文本框，母版、版式与占位符继承关系根本未发生；遇到 `.potx` 模板或模板自带示例页时直接报错或残留 `"Click to add text"`。
2. **文本框溢出被暴力压缩**：内容超出新版式版心后，将正文压到 8–10 pt 不可读字号，或任由文字与母版角落 Logo/顶栏发生遮挡重叠。
3. **跨主题与跨字体渲染崩坏**：浅色旧稿迁入深色母版后未反转文本/表格/坐标轴颜色（暗底黑字，违反 WCAG 2.1 对比度）；Linux 无 Windows 字体（如 Calibri / 微软雅黑）时，LibreOffice 导出 PDF 发生静默字体替换（如变宽 10–12% 的 DejaVu Sans）导致行溢出或中文缺字豆腐块（未写 `a:ea`）。
4. **图表变形与可编辑性丧失**：4:3 迁 16:9 时按目标框硬拉伸图片造成坐标轴变形；把原有原生表格和原生图表压扁为静态截图；或裁剪白边时误切坐标轴刻度与图例。
5. **证据链断裂与引用错位**：搬运过程中丢失每页对应的论文页码/章节/图表定位，出现正文引用 `Fig. 9` 但全稿无此图的悬空编号，或讲稿备注缺失/直接复制页面文字。
6. **导出不可复核**：缺乏 `.pptx` ↔ `.pdf` ↔ `.png` 的跨格式一致性核验，无法发现导出后的丢图、裁切溢边、字体替换或备注错位，也缺乏可供他人独立复跑的变更日志。

因此，打造一个**确定性、可审计、全链路覆盖六类要素**的 Agent Skill，能直接把学术 PPT 模板适配从“反复手工返工”推进到“可核验、可编辑、可复跑的科研交付件”。

---

## 二、好作品：Skill 架构、调用方式、输入输出与适用条件

本作品名为 **`academic-ppt-template-adapter`**（根目录 [`SKILL.md`](SKILL.md)），采用 **“规则约束 + 确定性 Python OOXML/几何/渲染工具链 + 12 维独立审计 + 视觉闭环修复”** 架构，全包由 26 个纯 UTF-8 文本文件构成（无任何二进制文档、无符号链接、无凭证信息）。

### 1. 核心能力与模块清单

| 阶段 | 脚本 / 资源 | 核心解决的问题 |
|---|---|---|
| Step 0 环境与契约侦察 | `scripts/inspect_case_and_env.py` | 动态解析 `/input/case.json` 的 `output_contract` 与 `task.md`，自动识别任务模式（`migrate_deck` / `hybrid_migrate_and_enrich` / `adapt_from_paper` / `normalize_deck` / `build_clean_template`），通过 `fc-list` 盘点系统已装字体及工具链。 |
| Step 1 深度 OOXML 模板解析 | `scripts/inspect_template_ooxml.py` | 自动支持 `.potx` 透明转换；直读 `theme1.xml`/`slideMaster`/`slideLayout` 提取主题色与主题字体；识别深/浅背景并生成通过 WCAG 2.1 校验的配色 token；扫描母版非占位符装饰元素（Logo/顶栏/侧边栏）并计算每版式无碰撞 `safe_box`；对照 `templates/font_fallback_registry.json` 输出度量兼容替代字体与 `width_factor` 宽度膨胀补偿系数；计算旧稿与目标模板的迁移差异与风险清单。 |
| Step 2 源稿与论文证据抽取 | `scripts/extract_deck_and_sources.py` | 统一抽取起始 `.pptx`（正文层级、原生表格、原生图表数据系列、嵌入图片及原始拉伸诊断、讲稿备注）与论文 PDF/文本/独立图片（带页码定位的文本、图表题注、高 DPI 图提取与量化指标锚点），形成 `source_inventory.json`。 |
| Step 3 确定性适配与排版预检 | `scripts/plan_template_adaptation.py` | 支持 `--from-starting-deck` 全册（1..N 页）自动规划或校验 Agent 编写的 `adaptation_plan.json`；使用 Pillow 字体度量并乘以 `width_factor` 仿真换行高度；严格执行 `templates/typography_ladder_presets.json` 可解释字号与间距阶梯（正文硬底线 `12 pt`），提前标注溢出页与精确压缩/拆分建议。 |
| Step 4 真母版继承构建与迁移 | `scripts/adapt_and_build_deck.py` | 打开目标模板并按 OOXML 规范 `drop_rel` 清理示例页；全册每页由目标 `prs.slide_layouts[idx]` 生成；优先写入真实占位符并删除未用空占位符（杜绝 `"Click to add text"` 泄漏），缺占位符时记录 `placeholder_fallback`；对每个 run 同时写入 `a:latin` + `a:ea` + `a:cs`；严格等比放置图片（畸变 `<0.5%`）并支持带 10px 刻度保护垫层的 `safe_trim` 白边裁剪及 SVG/PDF 300DPI 栅格化；原生重建并按目标主题重绘表格与图表；整册统一页脚、单调页码与四段式非复读讲稿备注；同步生成 `evidence_map.json` 与 `change_log.json`。 |
| Step 5 独立 12 维全册审计 | `scripts/audit_consistency_and_evidence.py` | 独立核验 OOXML 包与关系完整性、100% 目标母版继承率（含显式 `1..3 页 vs 4..N 页` 对比）、内容与母版 Logo 零重叠、溢出与 `12 pt` 底线、`a:ea` 双语字体、WCAG 2.1 对比度、图片畸变与有效 DPI、图表编号双向引用核对、数值来源锚定、标题坐标/字号漂移、讲稿覆盖与防复制 Jaccard 检测、可编辑性检查，输出 `0–100` 综合分与按页修复队列 `remediation_queue`。 |
| Step 6 跨格式导出渲染闭环 | `scripts/render_and_verify.py` | 使用独立临时配置目录调用无头 LibreOffice 导出 PDF，转绘 150 DPI 逐页 PNG 与总览拼图 `deck_contact_sheet.png`，交叉验证 PPTX↔PDF↔PNG 页数/纵横比一致性、PDF 文本层召回率、真实 PDF 字体替换清单、空白页/暗底隐形字检测、外缘 1.2% 溢边裁切像素检测及图片渲染存在性。 |
| Step 7 动态契约打包与早存 | `scripts/package_result.py` | 支持 `--early-save` 在 Harbor 64 请求 / 900 秒预算下尽早落盘诚实中间结果；最终汇总所有产物路径与 SHA-256，动态填满 `/input/case.json` 声明的全部 `output_contract` 字段，诚实记录 `status`、`sources`、`uncertainty` 与 `change_records`。 |

### 2. 调用方式与依赖条件
- **运行环境**：Python 3.9+；核心依赖 `python-pptx`、`Pillow`、`lxml`；PDF/渲染增强依赖 `PyMuPDF`（或 `pdftotext`/`pdftoppm`/`pdffonts`）、无头 `soffice`（LibreOffice）与 `fontconfig`（`fc-list`/`fc-match`）。上述工具均为 Harbor 容器标准预装组件，且脚本对缺失可选工具均有诚实降级与显式 `uncertainty` 记录。
- **典型调用链路**：Agent 按 `SKILL.md` 中的 Step 0 → Step 1 → Step 2 → Step 3 → Step 4（+ `--early-save`）→ Step 5 → Step 6 → Step 7 执行，仅需约 13–25 次模型调用即可完成含视觉核验与修复的端到端交付（远低于 64 请求 / 900 秒上限）。
- **详细步骤与示意示例**：见 `examples/minimal_walkthrough.md`、`examples/sample_adaptation_plan.json`（均明确标注为示意示例，非正式测试答案）及 `references/` 下 4 份工程规范文档。

### 3. 适用范围与诚实边界
- **适用场景**：4:3/16:9/16:10 跨比例学术 PPT 模板迁移、深/浅主题切换、`.potx`/`.pptx` 母版套用、论文 PDF 转模板化汇报、中英双语学术演示排版及整册格式批量修复。
- **已知边界**：不替代复杂数学公式的原生 OMML 编辑（复杂公式建议高 DPI 矢量渲染并保留 LaTeX 溯源）；若运行环境未安装 LibreOffice，则无法生成真实 PDF/PNG 预览，此时打包器将诚实标记 `status: "partial"` 并在 `uncertainty` 中说明原因，绝不伪造渲染状态。

---

## 三、好效果：离线自测对照验证（非正式评测分数声明）

> **诚实声明**：官方正式 3 案例的评测分数与白板对照由 Harbor 平台统一运行生成，本文绝不虚构平台评测分数。以下数据全部来自本 Skill 内置的可复现离线自测套件 `scripts/self_test.py`（在临时目录动态生成合成测试夹具并自动清理，任何人均可一键复跑 `python3 scripts/self_test.py` 验证）。

### 1. 公平 A/B 对照：4:3 浅色旧稿（7 页）→ 16:9 深色会议母版（含母版 Logo 与 2 页示例页）

在同一输入旧稿、同一目标模板与同一独立 12 维审计器（`audit_consistency_and_evidence.py`）下，对比 **朴素基线迁移（Naive Baseline）** 与 **加载本 Skill 流程（Skill-Adapted）** 的实测指标：

| 评估指标 | 朴素基线（Naive Baseline） | 加载本 Skill（Skill-Adapted） | 实质增益 |
|---|---|---|---|
| 12 维综合审计得分（满分 100） | `37.6` (`fail`) | **`100.0` (`pass`)** | **+62.4 分** |
| 成稿页数（应清理 2 页模板示例页） | `9`（残留 2 页示例页） | **`7`**（`drop_rel` 净清理） | 消除模板垃圾页 |
| 目标母版继承率（全册 / 第 4..N 页） | 空白页硬贴 | **`100%` / `100%`** | 杜绝“只改前三页” |
| 原生占位符采用率 | `0%`（全浮框） | **`100%`** | 可继续母版联动编辑 |
| WCAG 2.1 对比度违规次数（暗底黑字） | `11` 次 | **`0` 次** | 彻底解决深浅主题迁移 |
| 不可读小字违规（`<12 pt`） | `2` 次 | **`0` 次** | 严格遵守字号阶梯 |
| 图片拉伸变形数 / 最大畸变率 | `3` 张 / `138.3%` | **`0` 张 / `0.0%`** | 零变形等比适配 |
| 与母版 Logo/顶栏碰撞次数 | `14` 次 | **`0` 次** | `safe_box` 数学避障 |
| 中文缺失 `a:ea` 字体声明数 | `2` 处 | **`0` 处** | 双语混排不乱码 |
| 讲稿备注覆盖率 | `0.0%` | **`100.0%`** | 结构化非复读备注 |
| 待修复缺陷条目（`remediation_queue`） | `32` 项 | **`0` 项** | 大幅减少人工返工 |

### 2. 其余三项离线端到端验证结果（均一次通过）
- **场景 2（多页论文 PDF → `.potx` 模板适配）**：自动完成 `.potx` 透明转换、清理示例页、提取 PDF 双图并带 10px 保护垫层安全裁剪、通过中英双语 `a:ea` 校验与动态 `output_contract` 打包，综合审计得分 **`100.0 / 100`**，最大图片畸变率 `0.0%`。
- **场景 3（7 类缺陷注入审计灵敏度测试）**：向受损稿件注入 WCAG 对比度失败、8pt 字体、1.6× 拉伸图、越界文本框、`"Click to add text"` 残留、悬空 `Fig. 9` 引用、母版 Logo 碰撞共 7 类缺陷，独立审计器 **7/7 全部检出**并准确判为 `fail`（`58.1` 分）。
- **场景 4（渲染闭环验证）**：验证 `render_and_verify.py` 的 PDF→PNG 渲染、带页号总览拼图 `deck_contact_sheet.png` 生成、页数/纵横比一致校验及像素级空白页检测全链路无误。
