"""Regression tests for xlsx_to_feature_table.py and xlsx_to_genbank.py.

Every workbook here is built in a temp folder from a short synthetic
sequence, so no real annotation data is needed. Run from the repo root:

    pip install openpyxl pytest
    python3 -m pytest -q tests
"""
import datetime
import os
import subprocess
import sys

import pytest
from openpyxl import Workbook

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, REPO)

import xlsx_to_feature_table as ft  # noqa: E402
import xlsx_to_genbank as gb  # noqa: E402

HEADERS = [
    "Feature Key", "Start", "End", "Gene #", "Product", "transl_table", "Codon Start",
    "Note", "Protein ID (gb only)", "db_xref (gb only)",
    "Other Qualifiers (gb only, key=value|key=value)",
    "Partial 5' end (Y/N)", "Partial 3' end (Y/N)",
]

# ATG GCT x5 TGA GGG x3 TTG AAA TGG TAA, then padding: 45 + 20 = 65 bp.
SEQ = "ATG" + "GCT" * 5 + "TGA" + "GGG" * 3 + "TTGAAATGGTAA" + "C" * 20


def feature(key, start, end, gene=None, product=None, transl_table=None, note=None,
            other=None, partial5=None, partial3=None, codon_start=None):
    return [key, start, end, gene, product, transl_table, codon_start, note, None, None, other,
            partial5, partial3]


def make_workbook(path, rows, seq=SEQ, info=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Record Info"
    ws.append(["Field", "Value"])
    fields = {
        "Locus/Sequence Name *": "TEST",
        "Organism *": "Test phage",
        "Molecule Type *": "genomic DNA",
        "Topology *": "linear",
        "Division *": "PHG - bacteriophage",
    }
    fields.update(info or {})
    for label, value in fields.items():
        ws.append([label, value])
    seq_ws = wb.create_sheet("Sequence")
    seq_ws.append(["Paste your nucleotide sequence below"])
    seq_ws.append([seq])
    feat_ws = wb.create_sheet("Features")
    feat_ws.append(["Fill in one row per feature"])
    feat_ws.append(HEADERS)
    for row in rows:
        feat_ws.append(row)
    wb.save(path)
    return wb


def convert(module, tmp_path, rows, **kw):
    xlsx = tmp_path / "in.xlsx"
    make_workbook(xlsx, rows, **kw)
    return module.convert(str(xlsx), str(tmp_path / "out.txt"))


def lines_with(text, needle):
    return [line.strip() for line in text.splitlines() if needle in line]


@pytest.mark.parametrize("module", [ft, gb])
@pytest.mark.parametrize("alias", ["same", "dot", "hardlink", "symlink"])
def test_output_cannot_overwrite_input_workbook(module, tmp_path, monkeypatch, alias):
    monkeypatch.chdir(tmp_path)
    source = tmp_path / "in.xlsx"
    make_workbook(source, [])
    original = source.read_bytes()
    if alias == "same":
        output = "in.xlsx"
    elif alias == "dot":
        output = "./in.xlsx"
    else:
        link = tmp_path / "output.xlsx"
        try:
            if alias == "hardlink":
                os.link(source, link)
            else:
                link.symlink_to(source)
        except OSError as exc:
            pytest.skip(f"{alias} unavailable on this filesystem: {exc}")
        output = link.name

    with pytest.raises(module.ConversionError, match="refusing to overwrite"):
        module.convert("in.xlsx", output)
    assert source.read_bytes() == original

    result = subprocess.run([sys.executable, module.__file__, "in.xlsx", output],
                            capture_output=True, text=True, check=False)
    assert result.returncode == 1
    assert "refusing to overwrite" in result.stdout
    assert "Traceback" not in result.stderr
    assert source.read_bytes() == original


# --- Gene # that isn't a whole number ------------------------------------

def test_feature_table_non_numeric_gene_number_does_not_crash(tmp_path):
    text, warnings = convert(ft, tmp_path, [feature("CDS", 1, 21, gene="12a", product="x")])
    assert "1\t21\tCDS" in text
    assert "locus_tag" not in text
    assert any("Gene #" in w and "12a" in w for w in warnings)


def test_genbank_non_numeric_gene_number_warns(tmp_path):
    text, warnings = convert(gb, tmp_path, [feature("CDS", 1, 21, gene="12a", product="x")])
    assert "/locus_tag" not in text
    assert any("Gene #" in w and "12a" in w for w in warnings)


def test_numeric_gene_number_still_makes_locus_tag(tmp_path):
    text, _ = convert(ft, tmp_path, [feature("CDS", 1, 21, gene=7, product="x")])
    assert "\t\t\tlocus_tag\tTEST_gp7" in text
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=7, product="x")])
    assert '/locus_tag="TEST_gp7"' in text


# --- Collection Date typed into Excel becomes a real date cell -----------

def test_genbank_collection_date_cell_is_formatted_for_genbank(tmp_path):
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                      info={"Collection Date": datetime.datetime(2025, 6, 15)})
    assert lines_with(text, "collection_date") == ['/collection_date="15-Jun-2025"']


def test_genbank_collection_date_month_only_cell(tmp_path):
    xlsx = tmp_path / "in.xlsx"
    wb = make_workbook(xlsx, [feature("CDS", 1, 21, gene=1, product="x")],
                       info={"Collection Date": datetime.datetime(2025, 6, 1)})
    ws = wb["Record Info"]
    for row in ws.iter_rows():
        if row[0].value == "Collection Date":
            row[1].number_format = "mmm-yy"
    wb.save(xlsx)
    text, _ = gb.convert(str(xlsx), str(tmp_path / "out.gb"))
    assert lines_with(text, "collection_date") == ['/collection_date="Jun-2025"']


def test_genbank_collection_date_text_is_unchanged(tmp_path):
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                      info={"Collection Date": "2025-06"})
    assert lines_with(text, "collection_date") == ['/collection_date="2025-06"']


# --- misc_feature product ------------------------------------------------

def test_genbank_keeps_misc_feature_product(tmp_path):
    rows = [feature("misc_feature", 1, 21, product="terminase site")]
    gb_text, _ = convert(gb, tmp_path, rows)
    ft_text, _ = convert(ft, tmp_path, rows)
    assert '/product="terminase site"' in gb_text
    assert "\t\t\tproduct\tterminase site" in ft_text


# --- Qualifiers whose values INSDC writes without quotes ------------------

def test_genbank_anticodon_and_transl_except_are_unquoted(tmp_path):
    other = "anticodon=(pos:25..27,aa:Trp,seq:cca)|transl_except=(pos:1..3,aa:Met)|function=x"
    text, _ = convert(gb, tmp_path, [feature("tRNA", 22, 45, product="tRNA-Trp", other=other)])
    assert "/anticodon=(pos:25..27,aa:Trp,seq:cca)" in lines_with(text, "anticodon")
    assert "/transl_except=(pos:1..3,aa:Met)" in lines_with(text, "transl_except")
    assert '/function="x"' in lines_with(text, "function")


def test_genbank_unquoted_qualifiers_parse_in_biopython(tmp_path):
    SeqIO = pytest.importorskip("Bio.SeqIO")
    other = "anticodon=(pos:25..27,aa:Trp,seq:cca)"
    convert(gb, tmp_path, [feature("tRNA", 22, 45, product="tRNA-Trp", other=other)])
    record = SeqIO.read(str(tmp_path / "out.txt"), "genbank")
    trna = [f for f in record.features if f.type == "tRNA"][0]
    assert trna.qualifiers["anticodon"] == ["(pos:25..27,aa:Trp,seq:cca)"]


# --- Translation ---------------------------------------------------------

def test_genbank_translation_table_11_still_translated(tmp_path):
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")])
    assert '/translation="MAAAAA"' in text


def test_genbank_unsupported_table_does_not_write_wrong_translation(tmp_path):
    # Under table 4, TGA is Trp, not a stop, so "MAAAAA" would be wrong.
    text, warnings = convert(gb, tmp_path,
                             [feature("CDS", 1, 33, gene=1, product="x", transl_table=4)])
    assert "/transl_table=4" in text
    assert "/translation" not in text
    assert any("transl_table 4" in w for w in warnings)


def test_genbank_rna_sequence_translates(tmp_path):
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                      seq=SEQ.replace("T", "U"), info={"Molecule Type *": "mRNA"})
    assert '/translation="MAAAAA"' in text


def test_genbank_minus_strand_translation(tmp_path):
    # Reverse complement of the 21-bp ORF, entered Start > End.
    from xlsx_to_genbank import reverse_complement
    orf = SEQ[:21]
    seq = "C" * 10 + reverse_complement(orf) + "C" * 10
    text, _ = convert(gb, tmp_path, [feature("CDS", 31, 11, gene=1, product="x")], seq=seq)
    assert "complement(11..31)" in text
    assert '/translation="MAAAAA"' in text


# --- Output encoding -----------------------------------------------------

@pytest.mark.parametrize("script,out_name", [
    ("xlsx_to_feature_table.py", "out.tbl.txt"),
    ("xlsx_to_genbank.py", "out.gb"),
])
def test_non_ascii_product_does_not_crash_on_non_utf8_system(tmp_path, script, out_name):
    xlsx = tmp_path / "in.xlsx"
    make_workbook(xlsx, [feature("CDS", 1, 21, gene=1, product="β-lactamase")])
    env = dict(os.environ, LC_ALL="C", LANG="C", PYTHONUTF8="0", PYTHONCOERCECLOCALE="0")
    out = tmp_path / out_name
    result = subprocess.run([sys.executable, os.path.join(REPO, script), str(xlsx), str(out)],
                            env=env, capture_output=True, text=True, encoding="utf-8")
    assert result.returncode == 0, result.stdout + result.stderr
    assert "β-lactamase" in out.read_text(encoding="utf-8")


# --- Partial markers stay as they were (regression guard) ----------------

def test_partial_markers_minus_strand(tmp_path):
    rows = [feature("CDS", 31, 11, gene=1, product="x", partial5="Y", partial3="Y")]
    ft_text, _ = convert(ft, tmp_path, rows, seq="C" * 40)
    assert "<31\t>11\tCDS" in ft_text
    gb_text, _ = convert(gb, tmp_path, rows, seq="C" * 40)
    assert "complement(<11..>31)" in gb_text


# --- Long qualifier values stay inside the line width ---------------------

def test_genbank_long_unbroken_value_is_wrapped(tmp_path):
    url = "https://example.org/" + "a" * 120
    product = "x" * 70
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product=product, note=f"see {url}",
                                             other="transl_except=(pos:" + "1" * 70 + ",aa:Met)")])
    assert max(len(line) for line in text.splitlines()) <= gb.LINE_WIDTH
    assert '/product="' + product[:40] in text


def test_genbank_long_value_round_trips_in_biopython(tmp_path):
    SeqIO = pytest.importorskip("Bio.SeqIO")
    product = "x" * 70
    convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product=product)])
    record = SeqIO.read(str(tmp_path / "out.txt"), "genbank")
    cds = [f for f in record.features if f.type == "CDS"][0]
    assert cds.qualifiers["product"][0].replace(" ", "") == product


# --- Duplicate Gene # ------------------------------------------------------

@pytest.mark.parametrize("module", [ft, gb])
def test_duplicate_gene_number_warns(tmp_path, module):
    rows = [feature("CDS", 1, 21, gene=3, product="a"), feature("CDS", 22, 45, gene=3, product="b"),
            feature("CDS", 46, 60, gene=4, product="c")]
    _, warnings = convert(module, tmp_path, rows)
    dup = [w for w in warnings if "Gene # 3" in w]
    assert len(dup) == 1 and "rows 3, 4" in dup[0]
    assert not any("Gene # 4" in w for w in warnings)


@pytest.mark.parametrize("module", [ft, gb])
def test_distinct_gene_numbers_do_not_warn(tmp_path, module):
    rows = [feature("CDS", 1, 21, gene=1, product="a"), feature("CDS", 22, 45, gene=2, product="b")]
    _, warnings = convert(module, tmp_path, rows)
    assert not any("is used on rows" in w for w in warnings)


# --- Locus/Sequence Name ---------------------------------------------------

def test_genbank_long_locus_name_warns(tmp_path):
    name = "Moonfish_phage_2026"
    text, warnings = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                             info={"Locus/Sequence Name *": name})
    assert text.startswith("LOCUS       " + name[:16] + " ")
    assert any("longer than 16" in w for w in warnings)
    assert f'/locus_tag="{name}_gp1"' in text


@pytest.mark.parametrize("module", [ft, gb])
def test_locus_name_with_spaces_warns(tmp_path, module):
    _, warnings = convert(module, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                          info={"Locus/Sequence Name *": "Moon fish"})
    assert any("contains spaces" in w for w in warnings)


@pytest.mark.parametrize("module", [ft, gb])
def test_ordinary_locus_name_does_not_warn(tmp_path, module):
    _, warnings = convert(module, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")])
    assert not any("Locus/Sequence Name" in w for w in warnings)


# --- Single-base features ------------------------------------------------

def test_genbank_single_base_location(tmp_path):
    rows = [feature("misc_feature", 5, 5, product="site"), feature("misc_feature", 9, 9, product="site2"),
            feature("misc_feature", 30, 20, product="range")]
    rows[1] = feature("misc_feature", 9, 9, product="site2", partial5="Y")
    text, _ = convert(gb, tmp_path, rows)
    assert lines_with(text, "misc_feature") == ["misc_feature    5", "misc_feature    <9..9",
                                                "misc_feature    complement(20..30)"]


def test_genbank_single_base_minus_strand_location():
    assert gb.build_location(7, 7, "-", False, False) == "complement(7)"


def test_feature_table_single_base_keeps_both_columns(tmp_path):
    text, _ = convert(ft, tmp_path, [feature("misc_feature", 5, 5, product="site")])
    assert "5\t5\tmisc_feature" in text


# --- FASTA header pasted into the Sequence sheet ---------------------------

def test_genbank_fasta_header_is_not_sequence(tmp_path):
    text, warnings = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                             seq=">TEST some phage, complete genome\n" + SEQ)
    assert f"{len(SEQ)} bp" in lines_with(text, "LOCUS")[0]
    assert '/translation="MAAAAA"' in text
    assert any("FASTA header" in w for w in warnings)


def test_feature_table_fasta_header_is_not_counted(tmp_path):
    _, warnings = convert(ft, tmp_path, [feature("CDS", 1, len(SEQ), gene=1, product="x")],
                          seq=">TEST\n" + SEQ)
    assert any("FASTA header" in w for w in warnings)
    assert not any("out of range" in w for w in warnings)


def test_fasta_header_in_its_own_cell(tmp_path):
    xlsx = tmp_path / "in.xlsx"
    wb = make_workbook(xlsx, [feature("CDS", 1, 21, gene=1, product="x")], seq=">TEST")
    wb["Sequence"].append([SEQ])
    wb.save(xlsx)
    text, warnings = gb.convert(str(xlsx), str(tmp_path / "out.gb"))
    assert '/translation="MAAAAA"' in text
    assert sum("FASTA header" in w for w in warnings) == 1


def test_plain_sequence_has_no_fasta_warning(tmp_path):
    _, warnings = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")])
    assert not any("FASTA" in w for w in warnings)


# --- RNA sequence in ORIGIN ------------------------------------------------

def test_genbank_rna_origin_uses_dna_alphabet(tmp_path):
    text, _ = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x")],
                      seq=SEQ.replace("T", "U"), info={"Molecule Type *": "mRNA"})
    origin = text.split("ORIGIN", 1)[1]
    assert "u" not in origin
    assert "atggctgctg" in origin


# --- Codon Start -----------------------------------------------------------

def test_codon_start_text_with_decimal(tmp_path):
    seq = "C" + SEQ
    gb_text, gb_warnings = convert(gb, tmp_path, [feature("CDS", 1, 22, gene=1, product="x", codon_start="2.0")],
                                   seq=seq)
    assert "/codon_start=2" in lines_with(gb_text, "codon_start")
    assert '/translation="MAAAAA"' in gb_text
    ft_text, ft_warnings = convert(ft, tmp_path, [feature("CDS", 1, 22, gene=1, product="x", codon_start="2.0")],
                                   seq=seq)
    assert "\t\t\tcodon_start\t2" in ft_text
    assert not any("Codon Start" in w for w in gb_warnings + ft_warnings)


@pytest.mark.parametrize("bad", [5, "0", "two"])
def test_codon_start_out_of_range_warns_and_uses_1(tmp_path, bad):
    gb_text, gb_warnings = convert(gb, tmp_path, [feature("CDS", 1, 21, gene=1, product="x", codon_start=bad)])
    assert "/codon_start=1" in lines_with(gb_text, "codon_start")
    assert '/translation="MAAAAA"' in gb_text
    assert sum("Codon Start" in w for w in gb_warnings) == 1
    ft_text, ft_warnings = convert(ft, tmp_path, [feature("CDS", 1, 21, gene=1, product="x", codon_start=bad)])
    assert "\t\t\tcodon_start\t1" in ft_text
    assert sum("Codon Start" in w for w in ft_warnings) == 1


# --- Template dropdowns cover rows past the shaded block -------------------

def test_template_dropdowns_reach_past_example_rows():
    from openpyxl import load_workbook
    wb = load_workbook(os.path.join(REPO, "GenBank_Annotation_Template.xlsx"))
    ws = wb["Features"]
    for dv in ws.data_validations.dataValidation:
        col = str(dv.sqref)[0]
        assert f"{col}500" in dv.sqref, (dv.formula1, str(dv.sqref))


# --- Decisions 2026-12-12 ---------------------------------------------------

def _mark_example(path, row):
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    wb = load_workbook(path)
    ws = wb["Features"]
    for c in ws[row]:
        c.font = Font(italic=True, color="375623")
        c.fill = PatternFill("solid", fgColor="E2EFDA")
    wb.save(path)


@pytest.mark.parametrize("module", [ft, gb])
def test_example_rows_are_skipped_with_warning(tmp_path, module):
    xlsx = tmp_path / "in.xlsx"
    make_workbook(xlsx, [feature("CDS", 39, 974, gene=1, product="tailspike protein",
                                 note="similar to gp52 in HRP29"),
                         feature("CDS", 22, 42, gene=2, product="real prot")])
    _mark_example(xlsx, 3)
    text, warnings = module.convert(str(xlsx), str(tmp_path / "out.txt"))
    assert "tailspike protein" not in text and "real prot" in text
    assert any("example row" in w and "Row 3" in w for w in warnings)
    assert not any("Row 4" in w and "example" in w for w in warnings)


def test_feature_table_does_not_write_other_qualifiers(tmp_path):
    rows = [feature("CDS", 1, 21, gene=1, product="x", other="function=kinase"),
            feature("tRNA", 30, 50, product="tRNA-Ile", other="anticodon=GAT"),
            feature("gene", 55, 60, gene=9, other="gene=abc")]
    text, _ = convert(ft, tmp_path, rows)
    assert "function" not in text and "anticodon" not in text and "abc" not in text
    text, _ = convert(gb, tmp_path, rows)
    assert "/function=" in text


def test_feature_table_writes_gene_above_trna_and_rrna_with_gene_number(tmp_path):
    rows = [feature("tRNA", 30, 50, gene=3, product="tRNA-Ile"),
            feature("rRNA", 52, 60, gene=4, product="16S"),
            feature("tRNA", 61, 65, product="tRNA-Ala")]
    text, _ = convert(ft, tmp_path, rows)
    lines = text.splitlines()
    i = lines.index("30\t50\tgene")
    assert lines[i + 1] == "\t\t\tlocus_tag\tTEST_gp3"
    assert lines[i + 2] == "30\t50\ttRNA"
    assert "52\t60\tgene" in lines
    assert "61\t65\tgene" not in lines


# --- Template example rows vs real data typed over them ---------------------

@pytest.mark.parametrize("module", [ft, gb])
def test_real_data_typed_over_example_row_is_converted_with_warning(tmp_path, module):
    xlsx = tmp_path / "in.xlsx"
    make_workbook(xlsx, [feature("CDS", 1, 21, gene=1, product="my real protein")])
    _mark_example(xlsx, 3)
    text, warnings = module.convert(str(xlsx), str(tmp_path / "out.txt"))
    assert "my real protein" in text
    assert any("Row 3" in w and "values were changed" in w for w in warnings)
