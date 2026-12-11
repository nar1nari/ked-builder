# AGENTS.md

Web UI (Russian) that wraps the `ked-builder` library to generate KED .docx files.

## Tooling
- Python 3.14 + `uv` (see `.python-version`); package uses the `uv_build` backend and `src/` layout.
- Install/sync: `uv sync`
- Run (binds 0.0.0.0:8000, no reload): `uv run ked-builder-web`
- Dev with reload: `uv run uvicorn ked_builder_web.app:app --reload`
- There is NO test suite, linter, or typechecker configured. Do not introduce fake test commands.
- Smoke check: `uv run python -c "from ked_builder_web.app import app"`

## Structure
- `src/ked_builder_web/__init__.py` — `main()` console entrypoint (`ked-builder-web`).
- `src/ked_builder_web/app.py` — FastAPI app; routes `/` (form), `/generate` (build+download .docx), `/parse-plan` (read xlsx metadata).
- `src/ked_builder_web/templates/index.html` — single-file HTML with inline CSS/JS; no static assets dir.

## Gotchas
- `ked-builder` comes from git, not PyPI (`[tool.uv.sources]`); pyproject does not pin a revision, `uv.lock` pins the commit. Refresh with `uv lock --upgrade-package ked-builder`.
- Imported library API: `from ked_builder import build_ked` and `ked_builder.program_info.get_program_year/code/name/name_kk`. The optional English mode is driven by the `include_english` checkbox: it requires `en_doc` and `program_name_en`, and if no custom `template_doc` is uploaded the library automatically uses the built-in `ked_template_eng.docx`.
- Auto-fill: the JS calls `/parse-plan` when an .xlsx is chosen and fills year/number/name/name_kk.
- Uploads are stored under `tempfile.gettempdir()/ked-builder-web` (`UPLOAD_ROOT`, created at import — temp dir must be writable) and cleaned up via `BackgroundTask` on success or in `finally`/`except`.
- Keep `templates.TemplateResponse(request, "index.html")` (request-first signature) for the installed FastAPI; the old `{"request": request}` form is not used here.
- All user-facing strings are Russian; keep new UI/error messages in Russian.
- Git: current branch is `web`; `master` is the initial scaffold. `origin` is `git@github.com:nar1nari/ked-builder.git` (the library repo), so pushing targets that repo.
