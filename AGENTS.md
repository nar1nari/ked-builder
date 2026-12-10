# AGENTS.md

## Project
`ked-builder` generates a "КЭД" (elective-discipline catalog) `.docx` from a
curriculum `.xlsx`, Russian/Kazakh program (ОП) `.docx` files, and an optional
academic-staff (ППС) `.xlsx`. Python 3.14, `uv`, src layout, one package:
`src/ked_builder`. `README.md` is empty — use the code, not docs.

## Commands
- `uv sync` — install deps (the `dev` group brings `ruff`).
- `uv run ked-builder --year <YYYY> --program-number <code> --program-name <RU> \
  --program-name-kk <KK> --xlsx-doc <УП.xlsx> --ru-doc <ОП RU.docx> \
  --kz-doc <ОП KZ.docx> --output-doc <out.docx> \
  [--template-doc <docx>] [--pps-doc <xlsx>]`
- `uv run ruff check .` / `uv run ruff format .` — the only quality gates.
- There are no tests, CI, typechecker, or pre-commit. Do not invent test commands.

## Architecture
- `src/ked_builder/__init__.py:main` = argparse CLI; `generate_ked.build_ked` orchestrates.
- `courses.get_courses` merges curriculum + RU/KZ OP + PPS into `Course`.
  Only courses whose `component` contains "выбор" are electives and end up in the catalog.
- `study_plan.py` independently re-reads the same `.xlsx` to render per-year plan tables.
- `utils.find_table_after_heading` finds tables by fuzzy heading text and skips TOC entries.
  Most extraction raises `ValueError` when template/document structure changes.

## Gotchas
- `src/ked_builder/templates/ked_template.docx` is loaded via `importlib.resources`
  and must remain packaged (`[tool.setuptools.package-data]`); don't move/delete it.
- XLSX layout is hardcoded: data starts at row 7; cols A–E = cycle, module, code,
  name, credits. Trilingual cells are `KZ / RU / EN`; the discipline number lives
  only in the EN code part.
- Headings/labels are matched by normalized text, not exact strings — renaming them
  in the template or OP breaks lookup.
- Missing mentors/program leads render as red "None" on purpose (manual-fill signal),
  not an error.
- DOCX edits use raw OXML because python-docx cannot insert after an anchor. Fonts
  must set `w:rFonts` for ascii/hAnsi/cs/eastAsia or Cyrillic falls back to the
  template font.
- `documents/` is gitignored local sample input, not package content. Comments and
  docstrings are in Russian — follow that convention.
