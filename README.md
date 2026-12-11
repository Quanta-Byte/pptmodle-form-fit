# Academic PPT Template & Format Adaptation（学术 PPT 模板与格式适配）

A deterministic, audit-first **Agent Skill** that turns a paper / study material + a target PowerPoint template into an editable, template-inheriting academic deck with page-level evidence mapping and repeatable rendering checks.

```
paper.pdf / figures + template.pptx  ──►  presentation.pptx + PDF + per-page PNG + result.json
```

## Why

Generic agents copy the whole paper into a default template, use blank layouts with floating text boxes, squash fonts to fit overflow, stretch figures, and skip export checks. This Skill forces **real master/layout/placeholder inheritance**, **evidence-traceable pages**, **font/size/geometry rules**, and a **six-dimension automated audit** that anyone can rerun.

## Pipeline (5 stages + compliance)

```
scripts/inspect_workspace.py    Stage 1a  contract / materials / environment
scripts/extract_source.py       Stage 1b  PDF text, sections, figure captions, page anchors
scripts/inspect_template.py     Stage 2   OOXML masters/layouts/placeholders/theme
scripts/plan_deck.py            Stage 3   deterministic deck-plan scaffold (Agent fills claims)
scripts/build_or_adapt_deck.py  Stage 4   layout-inheriting build / starting-deck adapt
scripts/render_and_audit.py     Stage 5   LibreOffice export + 6-dimension audit + result.json
scripts/check_submission_compliance.py   submission compliance scan (dev)
```

## Quick start

```bash
SKILL=/skills/weekly-skill      # installed Skill directory
python3 $SKILL/scripts/inspect_workspace.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/extract_source.py  --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/inspect_template.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/plan_deck.py --input-dir /input --work-dir /app/work --output-dir /app/output
# …fill deck_plan.json claims/bullets/notes/evidence_refs…
python3 $SKILL/scripts/build_or_adapt_deck.py --input-dir /input --work-dir /app/work --output-dir /app/output
python3 $SKILL/scripts/render_and_audit.py --input-dir /input --work-dir /app/work --output-dir /app/output
```

## Repository layout

```
SKILL.md                      workflow, decision tree, exception table
SUBMISSION.md                 task / solution / effect
docs/DESIGN_AND_SPEC.md       template spec, font ladder, CLI, environment, limits
examples/minimal_example.md   illustrative inputs/outputs (clearly marked)
schemas/                      deck_plan / template_contract / result JSON schemas
scripts/                      deterministic pipeline + compliance checker
```

## Key invariants

- **Real inheritance**: slides built on the template's layouts; text into placeholders — never blank-layout + floating boxes.
- **Evidence mapping**: every content slide carries `evidence_refs` (file, page, section, figure/table id, verbatim anchor, uncertainty).
- **Font & size ladder**: body ≥ 14pt, caption ≥ 10pt; missing theme fonts mapped via `fc-list` and recorded (latin + ea both set).
- **Aspect lock**: figures placed with contain-fit (< 1% distortion target); figures/tables bound by number *and* kind.
- **Honest partials**: early `result.json` checkpoint; failures and skipped slides recorded, never fabricated.

## Compliance (submission package)

```bash
python3 scripts/check_submission_compliance.py .
```

Enforces: 0 binary files, ≤50 UTF-8 text files, ≤500 KB each, ≤2 MB total, no symlinks, valid SKILL.md frontmatter, all `.py` compile + `--help`, no credentials or session paths.
