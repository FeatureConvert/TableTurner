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
            other=None, partial5=None, partial3=None):
    return [key, start, end, gene, product, transl_table, None, note, None, None, other,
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
