# Adding a New University Theme Pack

> **Agents / end users:** you do not need to edit the skill. Build once with
> `uv run "<SKILL_DIR>/scripts/build_deck.py" --org "<学校>" --template <school.pptx> --save-org ...`
> and the template is cached in `~/.cache/uni-slides/` for all future runs.
>
> **Contributors:** the preferred way to add a public school is a single `catalog.json`
> entry — see `CONTRIBUTING.md` in the repository. The options below create a
> bundled theme pack and are run **from a repository checkout**.

## Option A: Auto-Extract from an Existing School Template (Fastest)

```bash
uv run skills/uni-slides/scripts/inspect_pptx_template.py \
  path/to/official_school.pptx \
  --school-id ustc \
  --name-zh "中国科学技术大学" \
  --name-en "University of Science and Technology of China" \
  --short-name "USTC" \
  --out skills/uni-slides/templates/universities/ustc
```

Then register the new entry in `skills/uni-slides/templates/registry.json`.

## Option B: Create a Theme Pack Manually

1. Create folder `skills/uni-slides/templates/universities/<school_id>/`.
2. Add `theme.json` conforming to `skills/uni-slides/schemas/university_theme.schema.json`.
3. *(Optional, for local use)* Drop your official school files into:
   - `assets/official_logo.png` (or `.svg`) — automatically overrides the default monogram crest.
   - `pptx/template.pptx` — automatically used as the native PowerPoint master.
   - `latex/beamertheme<school>.sty` — automatically copied and loaded by the LaTeX Beamer renderer.
4. Register `<school_id>` and its Chinese/English aliases in `skills/uni-slides/templates/registry.json`.

## Copyright & Open-Source Policy

- Official university emblems, wordmarks, and proprietary PowerPoint masters belong to their respective universities.
- When contributing to an open-source repository, **commit only `theme.json` (VI color/typography tokens), open-source Beamer `.sty` files with compatible licenses (MIT/LPPL), and clean monogram placeholders**. Keep proprietary official `.pptx` or vector crests local (or document the university's official VI download URL in `official_resources.vi_portal_note`).
