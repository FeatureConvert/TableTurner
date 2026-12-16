# TableTurner: handoff

- Goal: turn a filled-in Excel template into a BankIt/WebSub feature table or a full GenBank flat file (.gb) for genome submissions.
- Done: v1.1.0 (Beta) released; validated end-to-end against one real published genome; README, TROUBLESHOOTING and examples cleaned up; "Coming soon" section lists held-back features.
- Held back pending science review: full INSDC feature keys, mat_peptide, spliced eukaryotic/viral genes, RNA virus genomes, RNA editing/readthrough (built and mechanically tested, not released).
- Next step: none scheduled; needs more labs/datasets to move out of Beta.
- Failing check: none known.
- Key files: `xlsx_to_genbank.py`, `xlsx_to_feature_table.py`, `build_template.py`, `GenBank_Annotation_Template.xlsx`, README.md.
- Goal: keep both converters (`xlsx_to_feature_table.py`, `xlsx_to_genbank.py`) producing correct NCBI output.
- Done (2026-12-12, cloud bug hunt, branch `duet/bug-hunt`): fixed 7 bugs, each with a test in `tests/test_conversion.py`
  (crash on a non-numeric Gene #, Excel date cells in Collection Date, misc_feature /product dropped from .gb,
  quoted /anticodon and /transl_except, wrong /translation for tables other than 1 and 11, RNA (U) sequences
  translating to X, crash writing non-ASCII text on a non-UTF-8 system). Moonfish example output unchanged.
- Done (2026-12-12, branch `duet/tableturner-leftovers`, on top of `duet/bug-hunt`): fixed 7 more of the bug hunt's
  open findings (long qualifier lines, duplicate Gene # warning, Locus/Sequence Name warnings, single-base locations,
  FASTA header on the Sequence sheet, `u` in ORIGIN, Codon Start checks) and extended the template's dropdowns to
  row 5000. Moonfish .gb changes only on gp54's one-base location (52934). The rest are questions in that PR.
- Tests: `pip install openpyxl pytest biopython`, then `python3 -m pytest -q tests` from the repo root (local only, no CI).
- Next step: review the open findings listed in the pull request (not fixed: they need a decision).
- Running jobs: none.

## Repository cleanup, 16 Dec 2026
Goal: one clean main branch with code available from GitHub.
Done: reconciled prepared instructions and preserved original branch tips in archive tags.
Retained current v1.1 converter behavior and reconciled prepared instructions/ignore rules. v2.0-wip (broader feature keys, splicing, mat_peptide, RNA editing and multi-segment support) remains preserved in archive tags because it is explicitly held pending scientific review. It is not enabled by this housekeeping task; published example output is unchanged.
Recovery: docs/REPOSITORY_ARCHIVE_2026-12-16.md.
Validation: 46 conversion tests passed; runtime source and published example outputs unchanged. Held v2 features remain archived. Independent Opus housekeeping review completed; preservation findings checked against native Git refs.
Next: resume prior feature work only as authorized. Canonical branch and archive tags are pushed and verified by the cleanup finalizer.
Running jobs: none started by this cleanup. Ignored logs: .cleanup-logs/.
