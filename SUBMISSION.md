# SUBMISSION

## 好任务：解决什么真实问题，为什么值得做

科研人员把论文做成汇报时，最耗时的不是「想讲什么」，而是「讲的内容能不能可靠地落到一个指定模板上」。现有 AI Agent 与通用工具的普遍失败模式是：

- 论文原文被整段粘进默认模板，**母版、版式、占位符继承关系并未真正发生**；
- 文本框溢出后靠把字号压到不可读来硬塞；
- 图表被拉伸变形，图号与正文引用错位；
- 只修好封面和前三页，其余页仍是旧模板；
- 导出 PDF 后字体被替换、图片丢失。

这些问题的共同根源是**任务边界不清、输入输出不固定、过程不可复核、关键证据缺失、失败后无法定位**。本作品把「模板套用 + 版式约束 + 字体颜色 + 图表适配 + 批量一致性 + 导出渲染」收敛为一个可被 Agent 调用的确定性 Skill，让产出从「看起来像 PPT」提升到「能进入真实科研流程、可被他人复跑逐页核对」。

## 好作品：方案怎么用，关键流程、输入输出与适用条件

**架构**：五阶段闭环 + 确定性工具链。脚本只做确定性的重活（OOXML 剖析、构建、导出、体检），Agent 只做内容判断（提炼主线、填主张与讲稿）。中间态全程 JSON 落盘，形成可复核链路。

1. **契约与素材解析**：`inspect_workspace.py` 读 `case.json`/`task.md`/环境；`extract_source.py` 真实提取 PDF 分页文本、章节、图题与页码锚点（PyMuPDF 缺失时降级 `pdftotext`）。
2. **OOXML 模板剖析**：`inspect_template.py` 输出 `template_contract.json`——母版/Layout/占位符几何、主题色板与主题字体、起始底稿结构。
3. **主线规划与证据映射**：`plan_deck.py` 产出 `deck_plan.json` 脚手架（页类型序列、版式分配、图题挂载），Agent 补全 `claim/bullets/speaker_notes/evidence_refs`。
4. **合规构建/改编**：`build_or_adapt_deck.py` 在真实 Layout 上建页、复用占位符、应用字号阶梯、做字体缺失映射、图表等比 contain 适配；支持 `build`（新建）与 `adapt`（把起始底稿迁移到目标模板）。
5. **导出 + 六维体检 + 自愈**：`render_and_audit.py` 经 LibreOffice 导出 PDF、`pdftoppm` 逐页 PNG，产出 `audit_report.json`（母版继承/几何溢出/图表比例/导出一致/证据契约/字体）与 `result.json`；Agent 按报错定向修复，最多 2 轮。

**输入**：`/input/case.json` + `task.md` + 实际材料（PDF/图件/模板 pptx/可选起始底稿 pptx）。**输出**：`/app/output/presentation.pptx` + `presentation.pdf` + `previews/page-*.png` + `result.json`（含 `case_id/status/sources/uncertainty/change_records/artifacts`）。

**适用条件**：目标是「论文/研究材料 → 指定模板的学术汇报」；模板为真实 `.pptx`（含母版与正文版式）；材料为带文本层的 PDF 或已提供的图件。不适用于论文正文写作、单表手工抽取、或无模板的即兴创作。

## 好效果：有无对比，效果如何

**本地自建对照测试**（开发期在 `/tmp/skill_self_test/` 完成，未使用任何官方正式案例）：

- 用脚本临时生成「多版式母版模板 + 6 页模拟论文 PDF + 图件 + 起始底稿」，分别跑通 **build（新建）** 与 **adapt（改编）** 两条路径。
- 两条路径均产出 6–8 页可编辑 pptx、PDF 与逐页 PNG；`audit_report.json` 六维 **0 fail**（`master_inheritance/geometry/image/export/evidence_contract/fonts` 全绿）。
- 验证了关键异常处置：主题字体 Calibri 不在系统字体中 → 自动映射 Noto Sans 并记录「原→替代」；超长正文 → 体检报 `text_overflow`（warn）并给出修复提示；图题「Table 1」不再误绑 `fig1.png`（kind 感知绑定）。
- 与基础 Agent 的典型差异（预期）：基础 Agent 倾向空白版式 + 浮空文本框 + 整段粘贴，且无导出体检；本 Skill 强制真实继承、证据映射与可复跑审计。**以上为方法层面说明，不含任何官方评测分数。**

**诚实声明**：正式案例与白板由平台提供，本作品未预置答案；最终质量以平台固定案例的对比评测为准。
