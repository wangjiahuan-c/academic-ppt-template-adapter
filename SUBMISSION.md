# 学术 PPT 模板与格式适配（`ppt-710fbc72`）作品提交说明（v2.1 工单契约与渲染闭环版）

## 一、好任务：这道题解决什么真实问题，为什么值得做

在真实科研汇报模板迁移中，一个极易做错的关键决策是：**把旧稿按默认文件名和旧页数直接套壳导出，却忽略外部工单指定的目标页数、总时长（秒/分钟）、目标文件名、必交讲稿或字段类型契约，甚至把截断的 29 行 CSV 预览或旧版 PDF 当作当前成稿放行**。

此外，在无第三方库（无 `python-pptx`/`lxml`/`Pillow`）的沙箱中，通用 Agent 常在第 4～N 页丢失目标母版/版式/主题继承链、将原生表格/图表压成静图、在深色模板下出现暗底黑字或黑线图隐身，或在渲染失败/必填项缺失时仍返回 `completed`。本题要求交付真正继承目标母版、可继续编辑、证据可逐页追溯且经过真渲染核验的成稿。

---

## 二、好作品：调用入口、依赖、最小示例、恢复策略与边界

本作品 `academic-ppt-template-adapter` v2.1（根目录 [`SKILL.md`](SKILL.md)）基于 **100% Python 3.9+ 标准库**运行核心 OOXML 与审计流程（零第三方 Python 依赖），渲染与 PDF 校验调用系统 `soffice`（LibreOffice）与 Poppler（`pdftoppm`/`pdftotext`/`pdfinfo`/`pdffonts`；Windows 本地无 LibreOffice 时支持 PowerPoint COM 回退）。

### 1. 四个核心入口与新增能力（v2.0 → v2.1）
1. **`scripts/analyze_case.py`（工单溯源与全量数据解析）**：自动读取 `/input/case.json`、`task.md` 及实际引用的工单/规范文件（如 `artifacts/slide-workorder.json`），逐项记录 `constraint_sources` 与冲突；区分精确页数（`exact`）与上限（`max`/`range`）、秒（`duration_seconds`）与分钟、必需与可选字段及字段类型、必交文件清单；CSV 全量统计真实行数（`row_count`）与 12 行预览分离；证据目录拆分原始来源数值（`primary_source_metrics`）与旧稿数值（`starting_deck_metrics`），避免旧稿错误自证。
2. **`scripts/build_deck.py`（构建前对齐与旧稿去向追踪）**：构建前校验文件名、受众、总秒数与页数对齐；精确页数不符时输出 `split_candidates`/`merge_candidates` 与缺口，**禁止复制空页**；`source_disposition` 逐页追踪旧稿页及必保图/表/原生图表的去向；`--early-save` 阶段存档不被拦截，及早落盘可用首版与诚实 `partial` 状态。
3. **`scripts/verify_deck.py`（全册 1..N 同等严格审计 + 原生图表回读 + 版本锚定）**：逐页核查 `slide -> slideLayout -> slideMaster -> theme` 完整关系链（第 4..N 页与前 3 页同等严格）；独立回读生成 PPTX 中的原生 `<a:tbl>` 与 `<c:chartSpace>`（核对表头、类别、系列与数值）；输出逐页/逐框 `ungrounded_metric_details` 与 `starting_deck_only_metrics` 定位清单供复查；记录 `pptx_sha256` 与 `pdf_sha256` 绑定版本。
4. **`scripts/finalize_result.py`（严格契约终审）**：移除按字段名乱猜塞对象并宣告完成的路径；核对必交文件可读性、必需字段实际 JSON 类型、页数契约、渲染页数一致与 PPTX↔PDF 哈希版本关联；任一项不满足时保留可用 PPTX，如实标注 `status: "partial"` 与 `failed_checks`，`--strict` 返回非零退出码。

### 2. 最小复跑命令与示意输出（示例，非正式案例答案）
```bash
python3 scripts/self_test.py
# 单案例四步流水线：
python3 scripts/analyze_case.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 scripts/build_deck.py --analysis /app/work/case_analysis.json --plan /app/work/deck_plan.json --work-dir /app/work --output-dir /app/output --early-save
python3 scripts/verify_deck.py --pptx /app/output/final_talk.pptx --analysis /app/work/case_analysis.json --evidence-map /app/output/evidence_map.json --out-pdf /app/output/final_talk.pdf --previews-dir /app/output/previews --out /app/work/verification_report.json
python3 scripts/finalize_result.py --analysis /app/work/case_analysis.json --output-dir /app/output --work-dir /app/work --verification /app/work/verification_report.json --strict
```
完整示意输入与计划模板见 [`examples/minimal_walkthrough.md`](examples/minimal_walkthrough.md) 与 [`examples/sample_deck_plan.json`](examples/sample_deck_plan.json)。

### 3. 失败恢复与适用边界
- **失败恢复**：按 64 请求 / 900 秒预算执行四节点检查点；阶段存档始终保留可用 PPTX；执行“一次批量检查 → 一次定点修复 → 一次复核”，不对软告警死循环。若运行环境缺失 PDF 渲染器，诚实落盘 `status: "partial"` 并在 `uncertainty` 中披露，不伪造预览或完成状态。
- **适用边界**：面向学术模板迁移、论文转模板 PPT 与整册格式规范化；不替代针对已有成稿内单句局部微调（禁止迁移母版场景）。

---

## 三、好效果：同输入旧版（v2.0）→ 新版（v2.1）离线对照与未解决限制

> 声明：以下均为本地离线可复现对照（未运行平台隐藏案例，未实测基础 Agent，不虚构任何平台分数）。

| 相同输入与测试项 | 旧版 v2.0 | 新版 v2.1 |
|---|---|---|
| 4 页 4:3 旧稿 + 深色 16:9 `.potx` + 外部工单（要求 6 页、360 秒、`final_talk.pptx`）+ 50 行 CSV | 工单未读出（页数/时长/受众均 `None`）、CSV 报 **29 行**、自动按 4 页构建无告警 | 工单全字段溯源读出（`exact=6`、`360s`、`PhD Thesis Committee`、`final_talk.pptx`）、CSV 精确报 **50 行**、检测 `4→6` 缺口并按证据拆成 6 页真导出 PDF + 6 张 PNG 逐页核验通过（两轮干净目录一致） |
| 浅色“最多 6 页（`max_slides=6`）”任务（4 页旧稿） | 与精确页数混用 | 识别 `mode=max`，4 页合法通过并真导出完成（`exit=0`, `completed`） |
| 4 项严格负例（删必交 `speaker_notes.md` / 整数字段给对象 / 替换旧 PDF / 渲染失败） | `--strict` 仍退出 `0`，整数字段被塞入对象，缺讲稿/旧 PDF 未拦截 | 4/4 全部拒绝报 `completed`（均保留可用 PPTX、标 `partial` 并列出 `failed_checks`、`--strict` 返回退出码 `1`） |
| 原有 5 项回归自测（含 7 页深色迁移、`.potx` 双语、8 类缺陷注入、无模板生成、零第三方库阻断） | 5/5 通过 | **5/5 全通过**（零退步） |

**当前未解决的限制**：`ooxml_engine.py` 在纯标准库下无法直接解析任意第三方复杂母版中的自定义动画、SmartArt 或非标准嵌套组形状；若目标模板含此类特殊对象，仍需在渲染 PNG 人工/视觉复核后做针对性版式调整。
