# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

Control de Gastos: a couple's shared expense tracker. Single shared fund, no split-by-person accounting. Free, mobile-friendly, built entirely on Google Sheets + Google Apps Script (no external hosting or paid APIs). See [PLAN.md](PLAN.md) for the full rationale and decisions behind the architecture.

## Architecture

- **Data store**: a Google Sheet, with six tabs — `Gastos` (Fecha, Categoría, Descripción, Monto, Subcategoría — column E is optional and added lazily to existing sheets), `Categorías` (editable list of expense categories), `Subcategorías` (Categoría, Subcategoría — optional expense sub-categories; the budget stays per main category, and `getHojaSubcategorias()` creates the tab on first use), `Presupuesto` (Año, Mes, Categoría, Límite — one row per category per month it was explicitly edited; expenses only), `Ingresos` (Fecha, Categoría, Descripción, Monto), `CategoriasIngresos` (editable list of income categories). `setupSheets()` in [Code.gs](Code.gs) creates/repairs these five tabs and deletes any other sheet, so it's safe to re-run to reset structure. A month's budget carries forward to later months until a newer one is saved — see `presupuestoEfectivo(anio, mes)` in Code.gs, which picks the most recent Año/Mes row at or before the requested month.
- **Backend**: [Code.gs](Code.gs) is the only server-side file. The Apps Script project is **standalone**, not container-bound (`.clasp.json` has no `parentId`), so `SpreadsheetApp.getActiveSpreadsheet()` would return `null`. Every data function instead goes through `getSheet()`, which does `SpreadsheetApp.openById(SPREADSHEET_ID)`; `SPREADSHEET_ID` must be set to the real Sheet ID before pushing. `doGet(e)` routes between three HTML views based on the `page` query param (`?page=resumen` → Resumen, `?page=ingreso` → Ingreso, anything else → Formulario) and injects `appUrl` (the hardcoded `APP_URL` constant — `ScriptApp.getService().getUrl()` returned a URL shape that failed to open on this domain-restricted Workspace deployment) plus `authSuffix` (from `e.parameter.authuser`, e.g. `&authuser=5`) into the template, so in-page nav links resolve correctly despite Apps Script serving pages from a sandboxed iframe domain and keep working on multi-account phones — every nav link is built as `<?= appUrl ?>?page=...<?= authSuffix ?>`. `APP_URL` must be updated by hand if the user ever creates a new deployment. All spreadsheet reads/writes go through this file's functions — expenses: `getCategorias`, `addCategoria`, `addExpense`, `getPresupuesto`; income: `getCategoriasIngresos`, `addCategoriaIngreso`, `addIngreso`; both: `getResumen` (also computes `totalIngresos`, `disponible`, and per-category `porcentajeIngreso`). There is no other data-access layer.
- **Frontend**: [Formulario.html](Formulario.html) (expense entry), [Ingreso.html](Ingreso.html) (income entry, mirrors Formulario.html), and [Resumen.html](Resumen.html) (monthly summary with a Google Charts pie chart plus income/expense percentages) are self-contained HTML/CSS/JS files rendered via `HtmlService`. They call server functions through `google.script.run` — there is no REST API. All three link to each other via `<?= appUrl ?>?page=...`, not client-side routing.
- **No build step**: this is plain HTML/CSS/JS and Apps Script (`.gs`), not a bundled frontend. Edit files directly.

## Prohibited commands

Never run any of these. They are the user's to run, always:

```
git commit
git pull
git push
clasp push      # uploads local files to the Apps Script project
clasp deploy    # creates a new deployment version
```

Editing files, reading `git status` / `clasp status`, and `clasp open` are fine. But never
upload, deploy, commit, or sync anything. After a code change, stop and tell the user which
of the two `clasp` commands still need running.

## Development workflow

Code is written locally and pushed to the linked Apps Script project with `clasp` — it is not edited in the Apps Script web editor. (For the user's own use; do not run these yourself — see Prohibited commands.)

```
clasp push     # upload local files to the Apps Script project
clasp open     # open the project in the Apps Script editor (for manual testing/deploy)
```

There is no local runner, linter, or test suite — Apps Script code only runs inside Google's environment. To verify a change, the user pushes and exercises it from the Apps Script editor or the deployed web app.

Deployment is manual via `clasp deploy` or the Apps Script editor's "Deploy > Web app" flow (execute as owner, access shared with both partners or "anyone with the link"), per the plan's "Acceso desde el celular" section.

**Keep the `webapp` block in [appsscript.json](appsscript.json)** (`"executeAs": "USER_DEPLOYING"`, `"access": "ANYONE"`). Without it, deployments made with `clasp deploy` / `clasp redeploy` are created as library-only: Manage deployments shows no "Aplicación web" entry or URL, and opening the `/exec` URL gives Drive's "No se pudo abrir el archivo en este momento". If the app won't open, check this first, before suspecting `APP_URL`, the `/a/macros/<domain>/` prefix or the browser account. Also, in clasp 3.x the editor command is `clasp open-script` (not `clasp open`), and `clasp redeploy <deploymentId> -d "..."` updates an existing deployment so its URL stays the same.
