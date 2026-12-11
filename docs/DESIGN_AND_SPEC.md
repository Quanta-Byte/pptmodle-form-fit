# 设计与规格说明（DESIGN_AND_SPEC）

本文档面向复用者与评审，说明 Skill 的架构、脚本接口、模板准备规范、字号阶梯、字体与导出环境、以及边界声明。所有脚本均为**确定性、无状态副作用、可重复运行**，除工作区/输出目录外不写任何外部文件。

## 1. 架构：五阶段闭环 + 确定性工具链

```
inspect_workspace.py ─┐
extract_source.py   ──┤  阶段一  契约/素材/环境
inspect_template.py ──┤  阶段二  OOXML 母版剖析
plan_deck.py        ──┤  阶段三  确定性脚手架 (Agent 补内容)
build_or_adapt_deck.py 阶段四  合规构建/改编
render_and_audit.py ─── 阶段五  导出 + 六维体检 + result.json
check_submission_compliance.py  提交合规扫描 (开发期)
```

- **脚本做确定性工作**（解析、构建、导出、体检），**Agent 只做内容判断**（提炼主线、填写主张/讲稿/证据）。这一分工把 64 次请求/900s 的预算用于真正需要智能的部分。
- 所有中间态以 JSON 落盘（`workspace_report.json` / `source_index.json` / `template_contract.json` / `deck_plan.json` / `audit_report.json` / `change_records.json`），形成可复核链路。
- 每个脚本可用 `--input-dir/--work-dir/--output-dir` 覆盖默认路径（默认 `/input`、`/app/work`、`/app/output`），也支持环境变量 `SKILL_INPUT_DIR/SKILL_WORK_DIR/SKILL_OUTPUT_DIR`，因此可在容器与本地树间无缝移植。

## 2. 脚本 CLI 参数

| 脚本 | 特有参数 | 说明 |
|-|-|-|
| `inspect_workspace.py` | `--quiet` | 扫描输入、case.json、task.md、工具/字体/库 |
| `extract_source.py` | `--quiet` | PDF 文本/章节/图题/页码提取，图件索引 |
| `inspect_template.py` | `--template PATH` | 指定模板（缺省自动探测），输出 template_contract.json |
| `plan_deck.py` | `--slides N`、`--mode build\|adapt`、`--case-id` | 生成 deck_plan.json 脚手架并做 schema 校验 |
| `build_or_adapt_deck.py` | `--allow-incomplete` | 构建/改编 pptx；缺 claim 时 build 模式默认报错 |
| `render_and_audit.py` | `--skip-render` | 导出 PDF/PNG + 六维体检 + result.json |
| `check_submission_compliance.py` | `[SUBMISSION_DIR]` | 二进制/数量/大小/符号链接/frontmatter/语法/凭证扫描 |

通用 `--input-dir/--work-dir/--output-dir` 每个脚本都支持。

## 3. 模板准备规范（对模板提供者）

1. 必须是真实 `.pptx`，含至少一个 Slide Master 与 ≥1 个带正文占位符的 Layout。
2. 主题字体（`themeElements/fontScheme` 的 major/minor 的 latin/ea）应是明确字体；EA（中文字体）可缺省，构建器会按环境映射。
3. 主题色板（`clrScheme`）应给出 accent1–6；构建器只读取不修改主题。
4. 若模板自带示例页，构建器会清空后重建（并记录）。
5. 建议提供 0.5in 边距、正文区高约 5in 的常规 Layout；极窄或竖向版式会被 `content_region` 中位数统计自动排除。

## 4. 字号与间距阶梯

| 角色 | 默认 | 下限 | 说明 |
|-|-|-|-|
| 封面标题 | 38pt | 32pt | cover_title |
| 章节标题 | 32pt | 28pt | section |
| 页标题 | 28pt | 24pt | title |
| 副标题 | 20pt | 18pt | subtitle |
| 正文 | 16pt | 14pt | body |
| 二级正文 | 14pt | 13pt | body_l1 |
| 图注 | 12pt | 11pt | caption |
| 脚注 | 10pt | 10pt | footer |

行距系数 1.22，正文左右内边距 0.1in。`deck_plan.json` 可选 `font_ladder` 覆盖默认值（构建器校验下限）。溢出检测用 CJK/拉丁感知的逐字符换行估算（CJK 1.0em、ASCII 0.52em、空格 0.32em），与 `audit_report` 共用同一实现，保证构建与体检口径一致。

## 5. 字体与导出环境

- **字体探测**：`fc-list` 生成家族清单，按 `cjk_sans/cjk_serif/latin_sans/latin_serif` 分类。
- **缺失替换**：`choose_replacement_fonts` 先精确匹配、再模糊匹配，优先级 Noto CJK SC → Noto Sans CJK → Droid Sans Fallback（中文），Liberation/DejaVu/Arial（西文）；主题字体为衬线则映射到衬线族。每次替换写入 `change_records`（原→替代）。
- **latin + ea 同时设置**：对每个 run 写 `a:latin` 与 `a:ea`，避免中文回退导致版式错乱。
- **导出**：`soffice --headless --convert-to pdf`（捕获 stderr 中 font/substitute/missing 告警）→ `pdftoppm -png -r 120` 逐页预览。导出与 pptx 渲染一致性由 PDF 页数 == pptx 页数 == PNG 数核验。

## 6. 中间表示（IR）与 schema

- `schemas/deck_plan.schema.json`：页计划 IR，强制 `slide_index/slide_type/claim`，`evidence_refs` 逐项含 `source_file/page/section/figure_or_table_id/verbatim_anchor/uncertainty`。
- `schemas/template_contract.schema.json`：模板契约结构说明。
- `schemas/result.schema.json`：结果结构（`case_id/status/sources/uncertainty/change_records/artifacts`）。

## 7. 局限性与边界

- 文本溢出/重叠是**启发式估算**，非像素级真值；因此按 warn 处理，最终以渲染 PNG 目检为准。
- 图件裁剪/提取依赖 PyMuPDF；缺失时仅做图题与页码锚点（诚实降级），图件须由案例提供或整页渲染后人工裁剪。
- 页脚/页码占位符仅当模板 Layout 已含时才保留；不新增浮空页脚。
- 表格（Table N）默认不作为图片绑定；如需表格页，由 Agent 将表格内容转为文本或另行渲染图件。
- 跨文件母版移植不采用「复制 master」路径；adapt 模式是在目标模板上重建页并把起始底稿内容迁移进去，迁移记录可见。
- 不修改论文事实；涉及数值的页面必须与 `source_text.txt` 逐字核对。
