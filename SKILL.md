---
name: academic-ppt-template-fit
description: >
  Turn a fixed paper or study material plus a target PowerPoint template into an
  editable, template-inheriting academic deck (pptx + rendered PDF/PNG previews +
  speaker notes) with page-level evidence mapping and a repeatable audit. Use when
  the task is to build slides from a PDF/paper, re-template an existing deck, or
  fix template/layout/font/overflow/figure problems. Do NOT use for writing the
  paper itself, extracting a single data table by hand, or fabricating results.
---

# 学术 PPT 模板与格式适配（academic-ppt-template-fit）

本 Skill 把「论文/研究材料 + 目标模板」稳定转化为可编辑、真正继承母版、证据可追溯、导出可核验的学术汇报。核心是**确定性工具链 + Agent 只做内容判断**：脚本负责 OOXML 剖析、构建、导出与体检，Agent 负责读原文、提炼主线、填写页级主张与讲稿。

## 0. 红线（违反即无效）

1. **读真实文件**：一切以 `/input/case.json`、`/input/task.md` 与实际 PDF/PPTX/图件为准。禁止根据文件标签或先验猜测补造科学数据。
2. **真实继承**：优先复用模板 Layout 与 Placeholder（`slide.placeholders` 填入文本/图片）。**严禁全部用空白版式 + 浮空文本框硬拼**。
3. **证据映射**：除封面/章节页/目录页外，每页 `evidence_refs` 必须非空，精确到 `source_file`、`page`、`section`、`figure_or_table_id`、`verbatim_anchor` 与 `uncertainty`。
4. **不压字号硬塞**：正文 <14pt、脚注 <10pt 即判失败；溢出只能精简文字或拆页/分栏。
5. **早存盘**：第一次构建出可打开的 pptx 后**立即**生成 `result.json` 与导出件，再迭代；超时不空手。
6. **诚实状态**：材料缺失、无法判断、运行失败分别写明，不编造软件状态、分数或数据。

## 1. 输入 / 输出契约

- 输入：`/input/case.json`（含 `case_id`、`output_contract`、约束）、`/input/task.md`、实际材料（PDF 论文 / 图件 / 模板 `.pptx` / 可选起始底稿 `.pptx`）。
- 工作区：`/app/work`（中间产物：`workspace_report.json`、`source_index.json`、`source_text.txt`、`template_contract.json`、`deck_plan.json`、`audit_report.json`、`change_records.json`）。
- 输出：`/app/output/` 下 `presentation.pptx`、`presentation.pdf`、`previews/page-*.png`、`deck_plan.json`、`result.json`。
- 脚本目录记为 `$SKILL/scripts`（容器内 `$SKILL=/skills/weekly-skill`）。

## 2. 五阶段闭环（每阶段一条命令）

先确认依赖（缺 `python-pptx` 时安装；`pymupdf/fitz`、`pdfplumber` 均为可选，缺失自动降级）：

```bash
python3 -c "import pptx" 2>/dev/null || python3 -m pip install python-pptx
```

**阶段一：契约与素材解析**

```bash
python3 $SKILL/scripts/inspect_workspace.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/extract_source.py  --input-dir /input --work-dir /app/work --output-dir /app/output
```

读 `workspace_report.json` 确认 `case_id`、`output_contract`、目标页数/受众/时长；读 `source_index.json` + `source_text.txt` 掌握章节、图题、页码锚点。

**阶段二：OOXML 级模板剖析**

```bash
python3 $SKILL/scripts/inspect_template.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

`template_contract.json` 记录：幻灯片尺寸、安全区/内容区、母版与全部 Layout（索引、名称、占位符类型/几何）、主题色板与主题字体、起始底稿结构。

**阶段三：主线规划 + 页级证据映射（先规划后渲染）**

```bash
python3 $SKILL/scripts/plan_deck.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

脚本产出 `deck_plan.json` 脚手架（页类型序列、版式分配、图题挂载、证据占位）。Agent 随后**必须**逐页补全：

- `claim`：一页一个核心主张（不是整段原文）。
- `bullets`：控字数/控层级（每条 ≤ 约 20 词 / 40 字，最多 2 层）。
- `speaker_notes`：口语化讲稿 + 过渡逻辑。
- `evidence_refs`：精确来源定位；数值/结论必须与 `source_text.txt` 一致。
- `figures[].image_path`：图件实际路径；表若无对应图片则留空并诚实说明。

编辑后校验：`python3 $SKILL/scripts/plan_deck.py --work-dir /app/work --quiet`（若报 schema 错误则修复）。或直接由阶段四构建时报错定位。

**阶段四：合规构建 / 改编**

```bash
python3 $SKILL/scripts/build_or_adapt_deck.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

- `mode=build`：从目标模板新建；`mode=adapt`：把起始底稿内容迁移到目标模板版式（自动迁移 + 记录）。
- 构建器自动：清空模板示例页、按 Layout 建页、填入占位符、应用字号阶梯、做中英文字体缺失映射、图件等比 contain 适配、写入讲稿备注。

**阶段五：导出渲染 + 自动化体检 + 定向自愈**

```bash
python3 $SKILL/scripts/render_and_audit.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

LibreOffice 导出 PDF → `pdftoppm` 逐页 PNG；`audit_report.json` 给出六维体检（母版继承 / 几何溢出 / 图表比例 / 导出一致 / 证据契约 / 字体），并生成 `result.json`。

**定向自愈**（最多 2 轮，只修报错页）：读 `audit_report.json` 的 fail/warn → 回到 `deck_plan.json` 精简超长文案、修图号/图片路径、换更匹配版式 → 重跑阶段四、五。**不要**通过把字号压到下限以下来消除溢出。

## 3. 决策树

- **模式**：输入含起始底稿 `.pptx` 且任务要求「改编/统一模板」→ `adapt`；否则 `build`。
- **版式选择**：`plan_deck.py` 已按页类型→Layout 标签匹配；若目标模板缺该版式，回退到最近的含正文占位符版式，并在 `change_records` 记录「缺版式→降级」。
- **图片放置**：优先用 Layout 的 picture 占位符区域，否则用 `content_region`；一律 aspect-ratio lock（contain），多图按 2 列网格对齐。
- **页数**：以 `case.json` 的 `slide_count/target_slides/pages` 为准；缺省按封面→背景→问题→方法→实验→结果→分析→局限→结论→参考文献压缩/扩展。

## 4. 字号阶梯与排版（构建器内置）

| 角色 | 默认字号 | 下限 |
|-|-|-|
| 封面标题 | 38pt | 32pt |
| 章节标题 | 32pt | 28pt |
| 页标题 | 28pt | 24pt |
| 正文 | 16pt | **14pt** |
| 二级正文 | 14pt | 13pt |
| 图注 | 12pt | 11pt |
| 脚注 | 10pt | **10pt** |

行距系数 1.22；正文区左右内边距 0.1in。中英文对比度须满足 WCAG AA（正文对比度 ≥ 4.5:1），主题色与强调色由 `template_contract.json` 的主题色板给出。

## 5. 异常处理表

| 异常 | 识别 | 处置 |
|-|-|-|
| 缺版式 | 目标 Layout 在模板中不存在 | 降级到最近非空白版式，`change_records` 记录 |
| 缺占位符 | 目标页无 title/body/pic 占位符 | 用最近可用占位符；仍缺则记录「bullets dropped」并提示换版式，**不加浮空文本框** |
| 文本框溢出 | `audit_report` geometry.text_overflow | 精简文案或拆页/分栏，字号不低于下限 |
| 缺字体 | 主题字体不在 `fc-list` | `choose_replacement_fonts` 选最接近字体，latin+ea 均显式设置，记录「原字体→替代字体」 |
| 图表源失效 | `image_path` 缺失或文件不存在 | 记录 `figure_missing`；有 PDF 时用 `extract_source` 的裁剪/页码锚点定位，否则留空并写明 |
| 导出失败 | soffice/pdftoppm 缺失或退出非 0 | 捕获 stderr 字体/渲染告警；仍产出 pptx + 诚实 `partial` 状态 |
| 起始底稿脏格式 | adapt 迁移后仍有空页/乱序 | 仅构建有内容的页，其余记 `adapt_skipped_empty`，结果标 `partial` |

## 6. 完成标准（Definition of Done）

- `presentation.pptx` 可打开、可编辑，页序覆盖封面→结论，六要素（主线/页结构/图表引用/讲解逻辑/模板约束/导出渲染）齐全。
- `audit_report.json` 六维无 fail（`total_fail == 0`）；`result.json` 含 `case_id`、`status`、`sources`、`uncertainty`、`change_records`、`artifacts`，且覆盖 `case.json` 的 `output_contract` 全部字段。
- PDF 页数 == pptx 页数 == PNG 数；无空白页、无图片丢失。
- 他人可凭 `deck_plan.json` + `template_contract.json` + `source_index.json` + `change_records.json` 复跑并逐页核对。
