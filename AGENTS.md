# AGENTS.md: TableTurner

Public open-source tool (MIT, v1.1.0 Beta) that converts a filled-in Excel template (`GenBank_Annotation_Template.xlsx`)
into an NCBI BankIt/WebSub feature table or a full GenBank flat file (.gb). Python 3. See README.md (user docs),
TROUBLESHOOTING.md and HANDOFF.md (state). This repo is public: never add personal data, credentials or private paths.

## Build, run, test
- Install: `pip install openpyxl pytest biopython` (openpyxl alone is enough to run the converters).
- Convert: `python3 xlsx_to_feature_table.py in.xlsx out.tbl.txt` and `python3 xlsx_to_genbank.py in.xlsx out.gb`.
- Rebuild the template: `python3 build_template.py` (regenerates the .xlsx; check the diff of the template carefully).
- Tests: `python3 -m pytest -q tests` from the repo root (tests/test_conversion.py; no CI). Run before every commit.
- Reference example: `examples/moonfish/` (real published phage genome). Its generated output must not change unless a
  change is intended and explained.

## Conventions
- Output must follow NCBI feature table and GenBank flat-file rules exactly; do not approximate biology.
- Every bug fix gets a regression test in `tests/test_conversion.py`.
- Warnings printed by the scripts must stay meaningful (real data problems, not noise).
- One sequence record per workbook; one contiguous span per feature row (no join()); defaults transl_table=11,
  codon_start=1. Features listed under "Coming soon" in README.md are intentionally not released: do not enable them.

## Gotchas
- Excel caps a cell near 32,767 characters, so sequences are split across cells.
- Date cells and non-numeric Gene # values have caused crashes before; keep those tests passing.
- The bundled Claude skill lives in `.claude/skills/genbank-converter/`; keep it consistent with the scripts.

## Long jobs
None.

## Safety
- No secrets or personal information in any file, commit message or example data. Never read .env, .p8 or .pem files.
- Never force-push, rewrite shared history, or delete branches you did not create.

Here: no new long jobs for repository housekeeping; ignored cleanup logs: `.cleanup-logs/`.
