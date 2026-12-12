# TableTurner: handoff

- Goal: keep both converters (`xlsx_to_feature_table.py`, `xlsx_to_genbank.py`) producing correct NCBI output.
- Done (2026-12-12, cloud bug hunt, branch `duet/bug-hunt`): fixed 7 bugs, each with a test in `tests/test_conversion.py`
  (crash on a non-numeric Gene #, Excel date cells in Collection Date, misc_feature /product dropped from .gb,
  quoted /anticodon and /transl_except, wrong /translation for tables other than 1 and 11, RNA (U) sequences
  translating to X, crash writing non-ASCII text on a non-UTF-8 system). Moonfish example output unchanged.
- Tests: `pip install openpyxl pytest biopython`, then `python3 -m pytest -q tests` from the repo root (local only, no CI).
- Next step: review the open findings listed in the pull request (not fixed: they need a decision).
- Running jobs: none.
