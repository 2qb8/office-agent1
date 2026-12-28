# Changelog

## 1.6.0 — 2026-12-28

- Added the recipe-first pipeline: profile the job folder, pick a recipe, plan one checked spec, build locally, check the result, and cache the spec so a rerun needs no model.
- Added two real recipes, `docx_edit_format` and `xlsx_data_task`, with schemas, local builders, checks and example specs.
- Added a model cost log: each recipe run records every model call's route, provider, model, token counts and estimated cost in `report.json` and `run.log`. The desktop window shows the total in simple words (see `docs/recipe-cost.md`).
- Added a strict repair stop: when a repair check fails, the run stops and shows the check messages instead of returning a warning.
