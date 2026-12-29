# input/ — incoming customer documents (local only)

Put the customer's technical specification here as `TZ.pdf`. This folder is **gitignored**
(except this README), so the files are never committed or pushed.

## Run the pipeline

    python3 tools/pipeline.py --code TZ-2026-001 --customer "Заказчик" --object "Объект"

Options: `--pdf <path>` (another file), `--revision`, `--date YYYY-MM-DD`, `--proposal-number`.
`--customer` and `--object` are required: the pipeline does not copy names out of the ТЗ.

## Result

`build/<code>/` contains:

- `new-project.json` — the project file (BOM, placement, specification).
- `new-project.xlsx` — specification in the Gen_TKP layout (prices left blank).
- `ТКП_полный.docx` — full commercial offer (ТКП).
- `manifest.json` — file list with sizes and SHA-256.

The structural scheme is not produced here; it is drawn in the browser app (`index.html`).

## Before anything leaves this machine

Check the outputs. Only anonymised data may be committed or uploaded to GitHub.
