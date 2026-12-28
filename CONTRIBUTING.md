# Contributing a University Template to `uni-slides`

`uni-slides` keeps the Skill package itself **lightweight** (no bundled binaries; current size is shown in the README badge) by storing only **verified upstream URL metadata** inside [`skills/uni-slides/templates/catalog.json`](./skills/uni-slides/templates/catalog.json) — never binary `.pptx` files, images, or `.sty` archives.

When a student asks their AI Agent for their university, `uni-slides` downloads **only that single university's real template on demand** into `~/.cache/uni-slides/`.

Adding your university takes **~2 minutes** and a **single JSON entry PR**.

---

## 1. Find Real Open-Source Templates for Your University

Look for authentic, publicly accessible GitHub repositories maintained by your university's student union, TUG/LUG, lab, or alumni:

- **PowerPoint (`.pptx`)**: Must be a real `.pptx` file in a public GitHub repo (either native master-layout or slide-based template). `inspect_pptx_template.py` automatically detects whether it uses `master_layouts` or `clone_slides`.
- **HTML (Marp `.css`)**: Must contain a real Marp theme CSS with `/* @theme <ThemeName> */`.
- **LaTeX (Beamer `.sty`)**: Must contain a real `.sty` theme (e.g., `beamertheme*.sty` or `<School>.sty`) and its referenced logo/background images.

> **Important**: Please do **not** submit AI-generated mock templates or files re-uploaded without permission from intranet-only portals.

---

## 2. Add One Entry to `skills/uni-slides/templates/catalog.json`

Add your school inside the `"universities"` array in [`skills/uni-slides/templates/catalog.json`](./skills/uni-slides/templates/catalog.json). You only need to include the formats that actually exist publicly (`pptx`, `marp`, `beamer`, or `beamer_collection_code`):

```json
{
  "id": "demo",
  "name_zh": "示例大学",
  "name_en": "Demo University",
  "short_name": "DEMO",
  "tier": "211",
  "aliases": ["示例", "示例大学", "Demo", "DEMO"],
  "primary_color": "#004098",
  "sources": {
    "pptx": {
      "repo": "owner/repo-name",
      "branch": "main",
      "raw_file": "path/to/official_template.pptx"
    },
    "marp": {
      "repo": "owner/marp-theme-demo",
      "css_file": "themes/demo.css",
      "theme_name": "demo"
    },
    "beamer": {
      "repo": "owner/demo-beamer-theme",
      "main_sty": "beamerthemedemo.sty"
    }
  }
}
```

### Field Notes

| Field | Required | Notes |
| --- | --- | --- |
| `id` | Yes | Lowercase alphanumeric + hyphen (e.g. `tongji`, `sysu`, `uestc`). Must be unique. |
| `name_zh` | Yes | Official Chinese name (e.g. `同济大学`). |
| `tier` | Yes | One of `985`, `211`, `ucas`, `hk_mo`, `double_first_class`, `featured` (`workplace_preset` is reserved). `verify_catalog.py` rejects anything else. |
| `aliases` | Yes | Common Chinese/English abbreviations students type (e.g. `["同济", "同济大学", "Tongji", "TJU"]`). |
| `primary_color` | Yes | Official VI hex color (`#RRGGBB`), used for charts and accents. |
| `sources.pptx` | Optional | `repo` (`owner/name`), exact `branch` (`main` or `master`), and exact `raw_file` path inside the repo. |
| `sources.marp` | Optional | `repo`, plus optional `css_file` & `theme_name` (auto-detected if omitted). |
| `sources.beamer` | Optional | `repo` and `main_sty` filename. |

---

## 3. Verify Your Entry Locally

Run the catalog validator (both schema + live GitHub link check):

```bash
uv run skills/uni-slides/scripts/verify_catalog.py --check-remote
```

Then test an end-to-end build for your university:

```bash
uv run skills/uni-slides/scripts/build_deck.py \
  --ir skills/uni-slides/examples/course_report.ir.json \
  --school "示例大学" \
  --formats pptx,html,latex \
  --out /tmp/test_demo_deck
```

Check that:
1. `verify_catalog.py --check-remote` returns `"ok": true` with `"errors": []` and `"remote_failures": []`.
2. `build_report.json` reports `"ok": true` and `skills/uni-slides/` itself remains clean (`git status` shows only your edit to `catalog.json`, never downloaded binary files).
3. `uv run pytest -v` passes completely.
4. Regenerate the coverage docs so README / `docs/UNIVERSITIES.md` numbers stay in sync (CI runs this with `--check`):
   ```bash
   uv run scripts/generate_universities_doc.py
   ```

---

## 4. Open a Pull Request

Include:
- The university name and upstream GitHub repo URL(s).
- Which formats were tested (`pptx` / `html` / `latex`).
- (Optional) A screenshot of the generated cover & content slide!
