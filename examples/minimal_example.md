# 最小调用示例（Minimal Example）

> **以下仅为示意输入/输出，用于说明接口与完整流程，不是任何正式测试案例的结果。** 正式案例由平台提供，此处所有文件名、数值与文案均为虚构。

## 1. 输入目录结构（示意）

```
/input/
├── case.json          # 任务契约
├── task.md            # 任务说明
├── paper.pdf          # 论文（真实文本层）
├── template.pptx      # 目标模板（含真实多版式母版）
└── figures/
    ├── fig1.png
    └── fig2.png
```

`case.json`（示意）：

```json
{
  "case_id": "example-case-001",
  "output_contract": {"pptx": "editable deck", "pdf": "rendered export", "previews": "per-page PNG"},
  "constraints": {"title": "Example Study", "audience": "domain researchers", "time_minutes": 12, "slide_count": 8, "language": "en"}
}
```

`task.md`（示意）：

```markdown
# Task
Turn paper.pdf into an 8-slide academic deck using template.pptx.
Keep every claim traceable to a page/figure; keep the deck editable.
```

## 2. 执行命令（示意）

```bash
SKILL=/skills/weekly-skill   # 容器内 Skill 安装目录
python3 $SKILL/scripts/inspect_workspace.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/extract_source.py  --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/inspect_template.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/plan_deck.py --input-dir /input --work-dir /app/work --output-dir /app/output
# ……Agent 阅读 source_text.txt 并补全 deck_plan.json 的 claim/bullets/speaker_notes/evidence_refs……
python3 $SKILL/scripts/build_or_adapt_deck.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/render_and_audit.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

## 3. 示意 `deck_plan.json`（节选）

```json
{
  "case_id": "example-case-001",
  "mode": "build",
  "slides": [
    {
      "slide_index": 6,
      "slide_type": "results",
      "title": "4 Results",
      "layout_index": 1,
      "layout_name": "Title and Content",
      "master_index": 0,
      "claim": "The surrogate reaches MAE 0.11 eV on the held-out set.",
      "bullets": [{"text": "MAE 0.11 eV vs DFT reference", "level": 0}],
      "figures": [{"id": "Figure 2", "image_path": "/input/figures/fig2.png", "strategy": "contain"}],
      "speaker_notes": "Walk the parity plot and the 0.11 eV number.",
      "evidence_refs": [
        {"source_file": "/input/paper.pdf", "page": 4, "section": "4 Results",
         "figure_or_table_id": "Figure 2", "verbatim_anchor": "MAE reaches 0.11 eV",
         "uncertainty": "number reported in source text, page 4"}
      ]
    }
  ]
}
```

## 4. 示意 `result.json`（节选）

```json
{
  "case_id": "example-case-001",
  "status": "success",
  "output_contract": {"pptx": "editable deck", "pdf": "rendered export", "previews": "per-page PNG"},
  "sources": [{"file": "/input/paper.pdf", "kind": "pdf", "pages": 6, "engine": "pdftotext"}],
  "uncertainty": ["figure 1 image not shipped; caption referenced only"],
  "change_records": [{"scope": "fonts", "action": "substitute", "detail": "Calibri -> Noto Sans"}],
  "artifacts": {
    "pptx": "/app/output/presentation.pptx",
    "pdf": "/app/output/presentation.pdf",
    "previews": ["/app/output/previews/page-1.png", "/app/output/previews/page-2.png"]
  },
  "audit_summary": {"master_inheritance": {"pass": 1, "warn": 0, "fail": 0}}
}
```

## 5. 输出产物清单

- `presentation.pptx`：可打开、可继续编辑。
- `presentation.pdf` + `previews/page-*.png`：真实渲染件。
- `deck_plan.json` / `source_index.json` / `template_contract.json` / `audit_report.json` / `change_records.json`：可复跑与逐页核对。
