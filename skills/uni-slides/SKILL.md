---
name: uni-slides
description: >-
  Build slides on a real university or company template: PPTX, offline HTML
  (Marp) or LaTeX Beamer. Use when the user names a school (清华, 复旦, 武大, HKU…)
  or an organization and wants a defense, proposal, seminar or course deck
  (答辩/开题/组会/课程汇报) or a work report, review, pitch or training deck
  (工作汇报/复盘/宣讲/培训), or hands you their own .pptx template.
---

# uni-slides

Put the user's content onto the **real** template of the school or organization they name, without changing that template's look. Never make up a template. If no real template is available for a format, say so plainly and ask the user for one.

## Setup

- `<SKILL_DIR>` means the directory that contains this file. Run every script as `uv run "<SKILL_DIR>/scripts/<name>.py"`. Each script declares its own dependencies (PEP 723), so it works from any directory. Don't use `uv run python …` and don't use paths relative to the repo.
- If `uv` is missing, offer to install it: `curl -LsSf https://astral.sh/uv/install.sh | sh`. HTML output also needs Node.js, because Marp is run through `npx`. The visual check needs LibreOffice.
- Templates are downloaded on demand into `~/.cache/uni-slides/` (override with `UNI_SLIDES_CACHE_DIR`). Download progress is printed to stderr. If GitHub is slow, set `UNI_SLIDES_GH_PROXY=<prefix-style mirror>`.

## Workflow

### 1. Collect what is missing

Ask only for what the user hasn't given you:
- the school or organization
- the format: `pptx`, `html` or `latex`. Use `pptx` when the user doesn't say.
- the content: a topic, an outline, or a file (`.pdf`, `.docx`, `.md`)

### 2. Find the template

```bash
uv run "<SKILL_DIR>/scripts/discover_template.py" --org "<school or org>" --format <pptx|html|latex> --auto-fetch
```

Read the JSON it prints:
- **`formats.<fmt>.ready == true`**: continue. If `available_pptx_variants` lists more than one style, use the one matching what the user asked for (`--variant <id>`). Otherwise use the default.
- **`network_hint` is present**: downloads failed. That is a network problem, not proof that the school has no template. Tell the user, then retry with `UNI_SLIDES_GH_PROXY`, or ask them to download the template and pass it with `--template`.
- **`requires_user_template == true`**: the template is intranet-only or private. Show the user `formats.<fmt>.user_prompt` and ask for their `.pptx` (or `.sty`). For workplace decks you can also offer the built-in business presets listed in [workplace-guidelines.md](references/workplace-guidelines.md). Don't build anything until you have one of these.

### 3. Extract the source document (only if the user gave a file)

```bash
uv run "<SKILL_DIR>/scripts/extract_source.py" <file> --out work/extracted --draft-ir work/draft.ir.json --scenario <scenario>
```

Use the real figures, tables, formulas and references listed in `work/extracted/source_manifest.json`. Never invent numbers or charts.

### 4. Write and validate the Slide IR (`work/deck.ir.json`)

Read [ir-authoring-guide.md](references/ir-authoring-guide.md) and the style guide for this deck type: [academic-guidelines.md](references/academic-guidelines.md) or [workplace-guidelines.md](references/workplace-guidelines.md). Then validate:

```bash
uv run "<SKILL_DIR>/scripts/validate_ir.py" work/deck.ir.json
```

### 5. Build

```bash
uv run "<SKILL_DIR>/scripts/build_deck.py" --ir work/deck.ir.json --org "<school or org>" --formats pptx --out work/output
# Template provided by the user, cached for next time (add --variant <name> to keep several styles per org):
uv run "<SKILL_DIR>/scripts/build_deck.py" --ir work/deck.ir.json --org "<org>" --template path/to/template.pptx --save-org --formats pptx --out work/output
```

### 6. Verify, then deliver

1. Open `work/output/build_report.json`. Check that `ok == true`, that the PPTX has `audit.layout_ok == true`, and that `placeholder_leftovers` is empty.
2. Check **`fidelity_summary`**. `native` means the real template was reused as-is. `derived`, `colors_only` and `generic` mean uni-slides generated the layout. For anything in `fidelity_warnings`, tell the user in plain words. Example: "The HTML version uses colors and a logo taken from the official PPTX; its layout is generic."
3. **Look at the slides.** The audit doesn't catch everything.
   ```bash
   uv run "<SKILL_DIR>/scripts/preview_deck.py" work/output/<deck>.pptx --out work/output/preview
   ```
   Open `contact_sheet.png`, and individual `slide_NN.png` files where needed. Look for text overflow or overlap, raw `$…$` or LaTeX, a wrong chapter number, empty or half-empty slides, and leftover sample text. Fix the IR, rebuild, and check again.
4. When you deliver, give the output paths, the upstream template source (`source_template` and the variant), and the fidelity level of each format.

## Rules

- Use only real data from the user's material. Never make up metrics, citations or charts.
- Keep the template's own fonts, colors, bullets and decoration. Don't add gradients, card grids or icons.
- Write inline math in any text field as `$…$`, for example `第 $l$ 层`. The PPTX renderer turns it into real subscripts and superscripts. To write a literal dollar sign, use `\$`.
- Give each slide a `section` that matches a TOC chapter, so the chapter numbers advance correctly.

## References

- [architecture.md](references/architecture.md): how templates are found, cached, rendered, and what each fidelity level means.
- [ir-authoring-guide.md](references/ir-authoring-guide.md): the IR layouts and their fields. The full schema is [deck_ir.schema.json](schemas/deck_ir.schema.json).
- [academic-guidelines.md](references/academic-guidelines.md) and [workplace-guidelines.md](references/workplace-guidelines.md): writing style and deck structures.
- [format-tradeoffs.md](references/format-tradeoffs.md): choosing a format, and troubleshooting.
- [add-university.md](references/add-university.md): adding a school to the catalog. The catalog itself is [catalog.json](templates/catalog.json).
