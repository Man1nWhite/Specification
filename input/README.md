# input/ — incoming customer documents (local only)

Drop the customer's files here. This folder is **gitignored** (except this README),
so the files are never committed or pushed.

## What to put here

| File | Purpose |
| --- | --- |
| `TZ.pdf` (or any `*.pdf`) | Customer technical specification (ТЗ). Source for a new project. |
| `questionnaire.csv` / `questionnaire.json` | Optional: filled questionnaire (опросный лист) with signal counts per section. |

## Pipeline (what the tools do with these files)

1. `python3 tools/anonymise_tz.py --pdf input/TZ.pdf --out <anonymised text>`
   — removes names, phones, e-mail and company names before anything else touches the file.
2. `python3 tools/new_job.py --pdf input/TZ.pdf --out <project.json> --build-all`
   — builds a project skeleton from the ТЗ and generates the Excel and Word outputs.
3. Review the anonymised result. Only anonymised data may be committed or uploaded to GitHub.
