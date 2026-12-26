#!/usr/bin/env python3
"""
xlsx_to_genbank.py — convert a filled copy of GenBank_Annotation_Template.xlsx
into a spec-compliant GenBank flat file (.gb).

Usage:
    python3 xlsx_to_genbank.py input.xlsx [output.gb]

Reads the "Record Info" and "Features" sheets and writes a GenBank flat file
with LOCUS / DEFINITION / ACCESSION / VERSION / KEYWORDS / SOURCE / ORGANISM /
REFERENCE / COMMENT / FEATURES / ORIGIN blocks, following the column layout
used by real NCBI GenBank records (verified against a live record, NC_012920,
and the NCBI feature-table spec at
https://www.ncbi.nlm.nih.gov/genbank/feature_table/).

Column conventions implemented:
  - LOCUS line: fixed-column fields (name @13, length @30-40 right-justified,
    'bp' @42-43, molecule type @48-53, topology @56-63, division @65-67,
    date @69-79).
  - FEATURES table: feature key starts at column 6, location/qualifiers start
    at column 22, lines wrapped to 79 characters with 21-space continuation
    indent.
  - ORIGIN: sequence in lowercase, 6 groups of 10 bases per line, right-
    justified 9-column position number.
"""
import os
import sys
import re
import textwrap
import datetime
from openpyxl import load_workbook

LINE_WIDTH = 79
FEATURE_KEY_COL = 6      # 1-based column where the feature key starts
QUALIFIER_COL = 22       # 1-based column where location/qualifiers start
QUAL_INDENT = " " * (QUALIFIER_COL - 1)

VALID_FEATURE_KEYS = {"source", "gene", "CDS", "misc_feature", "rRNA", "tRNA"}

# INSDC qualifiers whose values are written without double quotes, e.g.
# /anticodon=(pos:34..36,aa:Phe,seq:aaa) or /transl_except=(pos:...,aa:Met).
# Same list Biopython's GenBank writer uses (Bio.SeqIO.InsdcIO).
UNQUOTED_QUALIFIERS = {
    "anticodon", "citation", "codon_start", "compare", "direction", "estimated_length",
    "mod_base", "number", "rpt_type", "rpt_unit_range", "tag_peptide", "transl_except",
    "transl_table",
}
IUPAC_NT = set("ACGTUNRYSWKMBDHV")

MOL_TYPE_TO_LOCUS = {
    "genomic DNA": "DNA", "mRNA": "mRNA", "rRNA": "rRNA", "tRNA": "tRNA",
    "transcribed RNA": "RNA", "other DNA": "DNA", "other RNA": "RNA", "viral cRNA": "cRNA",
}

CODON_TABLE = {
    'TTT': 'F', 'TTC': 'F', 'TTA': 'L', 'TTG': 'L', 'CTT': 'L', 'CTC': 'L', 'CTA': 'L', 'CTG': 'L',
    'ATT': 'I', 'ATC': 'I', 'ATA': 'I', 'ATG': 'M', 'GTT': 'V', 'GTC': 'V', 'GTA': 'V', 'GTG': 'V',
    'TCT': 'S', 'TCC': 'S', 'TCA': 'S', 'TCG': 'S', 'CCT': 'P', 'CCC': 'P', 'CCA': 'P', 'CCG': 'P',
    'ACT': 'T', 'ACC': 'T', 'ACA': 'T', 'ACG': 'T', 'GCT': 'A', 'GCC': 'A', 'GCA': 'A', 'GCG': 'A',
    'TAT': 'Y', 'TAC': 'Y', 'TAA': '*', 'TAG': '*', 'CAT': 'H', 'CAC': 'H', 'CAA': 'Q', 'CAG': 'Q',
    'AAT': 'N', 'AAC': 'N', 'AAA': 'K', 'AAG': 'K', 'GAT': 'D', 'GAC': 'D', 'GAA': 'E', 'GAG': 'E',
    'TGT': 'C', 'TGC': 'C', 'TGA': '*', 'TGG': 'W', 'CGT': 'R', 'CGC': 'R', 'CGA': 'R', 'CGG': 'R',
    'AGT': 'S', 'AGC': 'S', 'AGA': 'R', 'AGG': 'R', 'GGT': 'G', 'GGC': 'G', 'GGA': 'G', 'GGG': 'G',
}
COMPLEMENT = str.maketrans("ACGTUNRYSWKMBDHVacgtunryswkmbdhv",
                            "TGCAANYRSWMKVHDBtgcaanyrswmkvhdb")


class ConversionError(Exception):
    pass


def warn(msg, warnings):
    warnings.append(msg)


def format_cell_value(cell):
    """Text for a Record Info value cell. Excel turns a date typed into a
    General cell (e.g. 15-Jun-2025, the template's own example) into a real
    date, which openpyxl returns as a datetime; str() of that gives
    "2025-06-15 00:00:00", which GenBank rejects as a collection_date. Write
    dates the way GenBank expects instead, keeping only the parts the cell's
    display format shows (a "mmm-yy" cell is a month, not a day)."""
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        fmt = (cell.number_format or "").lower()
        fmt = re.sub(r'"[^"]*"|\[[^\]]*\]', "", fmt)
        has_day = "d" in fmt or fmt in ("", "general")
        has_month = "m" in fmt or has_day
        if has_day:
            return value.strftime("%d-%b-%Y")
        if has_month:
            return value.strftime("%b-%Y")
        return value.strftime("%Y")
    return str(value).strip()


def parse_gene_number(gene_num, row, warnings):
    """Whole-number Gene # -> int; blank -> None. Anything else (e.g. "12a",
    12.5) gets a warning and no locus_tag, instead of a crash or a silently
    truncated, possibly duplicate, locus_tag."""
    if gene_num in ("", None):
        return None
    try:
        n = float(gene_num)
    except (TypeError, ValueError):
        n = None
    if n is None or n != int(n):
        warn(f"Row {row}: Gene # '{gene_num}' is not a whole number — no locus_tag or gp label written "
             f"for this row.", warnings)
        return None
    return int(n)


def parse_codon_start(value, row, warnings):
    """Codon Start -> 1, 2 or 3; blank -> 1. Text like "2.0" counts as 2.
    Anything else gets a warning and 1, so /codon_start and /translation
    agree (an out-of-range value used to be written as is while the
    translation fell back to frame 1 or skipped bases)."""
    if value in ("", None):
        return 1
    try:
        n = float(value)
    except (TypeError, ValueError):
        n = None
    if n is None or n != int(n) or int(n) not in (1, 2, 3):
        warn(f"Row {row}: Codon Start '{value}' is not 1, 2 or 3 — used 1.", warnings)
        return 1
    return int(n)


def duplicate_gene_numbers(features, keys, warnings):
    """Warn once per Gene # used on more than one row that gets a locus_tag:
    NCBI rejects a submission with duplicate locus_tags."""
    rows_by_num = {}
    for feat in features:
        if feat["feature_key"] not in keys:
            continue
        n = parse_gene_number(feat.get("gene_num", ""), feat["row"], [])
        if n is not None:
            rows_by_num.setdefault(n, []).append(feat["row"])
    for n, rows in sorted(rows_by_num.items()):
        if len(rows) > 1:
            warn(f"Gene # {n} is used on rows {', '.join(str(r) for r in rows)} — each row gets the same "
                 f"locus_tag, which NCBI rejects. Give each gene its own number.", warnings)


def check_locus_name(name, warnings):
    if re.search(r"\s", name):
        warn(f"Locus/Sequence Name '{name}' contains spaces — it breaks the LOCUS line and the locus_tags "
             f"built from it. Use letters, digits and underscores only.", warnings)
    if len(name) > 16:
        warn(f"Locus/Sequence Name '{name}' is longer than 16 characters — the LOCUS line shows only "
             f"'{name[:16]}' (locus_tags keep the full name).", warnings)


def reverse_complement(seq):
    return seq.translate(COMPLEMENT)[::-1]


# Alternate start codons that translate as Met when they're the TRUE first
# codon of a CDS, keyed by transl_table. Table 11 (bacteria/archaea/phage,
# this tool's default and the one it's validated against) has several;
# table 1 (standard) officially recognizes only ATG — CTG/TTG show up as
# alternates in some eukaryotic genomes, but that's organism-specific, not
# part of the default table, so they're deliberately left out here rather
# than guessed at. Any table value other than "1" falls back to the table 11
# set, matching this tool's bacteriophage-focused default.
START_CODONS_BY_TABLE = {
    "1": {"ATG"},
    "11": {"TTG", "CTG", "ATT", "ATC", "ATA", "ATG", "GTG"},
}


def translate_cds(seq_region, codon_start, warnings, label, partial5=False, transl_table="11"):
    """seq_region is already strand-corrected (5'->3' coding sense), uppercase.

    Per standard GenBank/NCBI translation convention (and genetic code table 11,
    used for bacteria/archaea/phage), the FIRST codon of a complete CDS is always
    translated as Met (M), even when it's an alternate start codon like GTG or
    TTG that would translate as Val/Leu anywhere else in the reading frame. This
    only applies when codon_start == 1 and the CDS is not 5'-partial (a partial
    CDS's first codon is a mid-gene fragment, not a true start codon). Which
    codons count as alternate starts depends on transl_table — see
    START_CODONS_BY_TABLE above."""
    try:
        codon_start = int(codon_start) if codon_start not in (None, "") else 1
    except ValueError:
        codon_start = 1
    start_codons = START_CODONS_BY_TABLE.get(str(transl_table).strip(), START_CODONS_BY_TABLE["11"])
    # RNA sequences (mRNA, viral cRNA) carry U; the codon table is in T.
    trimmed = seq_region[codon_start - 1:].replace("U", "T")
    protein = []
    for i in range(0, len(trimmed) - 2, 3):
        codon = trimmed[i:i + 3]
        aa = CODON_TABLE.get(codon, "X")
        if aa == "*":
            break
        protein.append(aa)
    if protein and codon_start == 1 and not partial5:
        first_codon = trimmed[0:3]
        if first_codon in start_codons and protein[0] != "M":
            protein[0] = "M"
    if not protein:
        warn(f"{label}: translation came out empty — check start/end/strand/codon_start.", warnings)
    return "".join(protein)


def wrap_header_field(label, value, width=LINE_WIDTH):
    """DEFINITION/ACCESSION/SOURCE-style header lines: 12-char label field,
    value starting col 13, continuation lines indented 12 spaces."""
    label_field = (label + " " * 12)[:12]
    indent = " " * 12
    wrapped = textwrap.wrap(value, width=width - 12) or [""]
    lines = [label_field + wrapped[0]]
    for cont in wrapped[1:]:
        lines.append(indent + cont)
    return lines


def format_locus_line(name, length, mol_type_label, topology, division, date_str):
    if len(name) > 16:
        name = name[:16]
    mol_type = MOL_TYPE_TO_LOCUS.get(mol_type_label, "DNA")
    name_f = name.ljust(16)
    length_f = str(length).rjust(11)
    moltype_f = mol_type[:6].ljust(6)
    topo_f = (topology or "linear")[:8].ljust(8)
    div_f = (division or "UNA")[:3].ljust(3)
    line = ("LOCUS" + " " * 7 + name_f + " " + length_f + " " + "bp" + " " +
            " " * 3 + moltype_f + "  " + topo_f + " " + div_f + " " + date_str)
    return line


def format_qualifier(key, value, is_translation=False, quoted=True):
    """Return a list of lines (each <= LINE_WIDTH chars) for a /key="value" qualifier."""
    if value is None or value == "":
        tag = f"/{key}"
    elif not quoted:
        tag = f"/{key}={value}"
    else:
        # INSDC spec: embedded double quotes in a free-text qualifier value
        # must be escaped by doubling them, e.g. /note="He said ""hi""".
        safe_value = str(value).replace('"', '""')
        tag = f'/{key}="{safe_value}"'
    if is_translation:
        return wrap_translation(tag)
    full_first_avail = LINE_WIDTH - len(QUAL_INDENT)
    if len(tag) <= full_first_avail:
        return [QUAL_INDENT + tag]
    # word-wrap on spaces; a single word longer than a whole line (a URL, a
    # product with no spaces) is split across lines, as NCBI does, so no
    # line passes LINE_WIDTH.
    wrapped = textwrap.wrap(tag, width=full_first_avail, break_long_words=True,
                             break_on_hyphens=False)
    return [QUAL_INDENT + w for w in wrapped]


def wrap_translation(tag):
    """Hard-wrap /translation="SEQ...' at fixed column width, matching NCBI style:
    first line fits after the opening tag, continuation lines are exactly
    (LINE_WIDTH - indent) characters."""
    avail = LINE_WIDTH - len(QUAL_INDENT)
    if len(tag) <= avail:
        return [QUAL_INDENT + tag]
    prefix_len = len('/translation="')
    first_chunk_len = avail - prefix_len
    header = tag[:prefix_len]
    rest = tag[prefix_len:]
    closing = rest.endswith('"')
    body = rest[:-1] if closing else rest
    lines = []
    first = body[:first_chunk_len]
    body = body[first_chunk_len:]
    lines.append(QUAL_INDENT + header + first)
    while body:
        chunk = body[:avail]
        body = body[avail:]
        if not body and closing:
            chunk = chunk + '"'
        lines.append(QUAL_INDENT + chunk)
    return lines


def format_feature_line(key, location):
    key_field = key.ljust(QUALIFIER_COL - FEATURE_KEY_COL - 1)  # pad to col 20 (15 wide)
    prefix = " " * (FEATURE_KEY_COL - 1) + key_field + " "
    avail = LINE_WIDTH - len(prefix)
    lines = []
    if len(location) <= avail:
        lines.append(prefix + location)
    else:
        wrapped = textwrap.wrap(location, width=avail, break_long_words=True,
                                 break_on_hyphens=False)
        lines.append(prefix + wrapped[0])
        for cont in wrapped[1:]:
            lines.append(QUAL_INDENT + cont)
    return lines


def build_location(start, end, strand, partial5, partial3):
    """start/end arrive already reordered ascending (start <= end); for '-'
    strand that means start holds the user's original End/column2 value and
    end holds the user's original Start/column1 value (see read_features()).

    The INSDC location grammar's '<'/'>' are tied to the smaller/larger
    genomic coordinate, not to reading direction: complement(x..y) reads
    from y down to x (INSDC feature table spec 3.4.2.1/3.4.3), so on the
    minus strand the biological 5' end is the LARGER coordinate and the
    biological 3' end is the SMALLER one — the opposite of the plus strand.
    That means the partial5/partial3 -> </> assignment must flip for '-'
    strand. Verified empirically by round-tripping through Biopython's
    GenBank parser: complement(<5..15) parses as a 3'-partial (BeforePosition
    on the smaller coordinate), complement(5..>15) as 5'-partial
    (AfterPosition on the larger coordinate).
    """
    s = str(int(start))
    e = str(int(end))
    if s == e and not partial5 and not partial3:
        # INSDC writes a single base as "467", not "467..467".
        return f"complement({s})" if strand == "-" else s
    if strand == "-":
        if partial3:
            s = "<" + s
        if partial5:
            e = ">" + e
    else:
        if partial5:
            s = "<" + s
        if partial3:
            e = ">" + e
    loc = f"{s}..{e}"
    if strand == "-":
        loc = f"complement({loc})"
    return loc


def read_record_info(ws):
    data = {}
    for row in ws.iter_rows(min_row=2, max_col=2):
        label_cell, value_cell = row[0], row[1]
        if label_cell.value is None:
            continue
        label = str(label_cell.value).replace("*", "").strip()
        data[label] = format_cell_value(value_cell)
    return data


EXAMPLE_FILL = "E2EFDA"   # the template's green example-row fill


# The template's sample rows: (Feature Key, Start, End, Gene #, Product, Note).
EXAMPLE_ROW_VALUES = {
    ("CDS", "39", "974", "1", "tailspike protein", "similar to gp52 in HRP29"),
    ("CDS", "1175", "1408", "2", "tail length tape-measure protein", "similar to Escherichia phage vB_Eco_F22"),
    ("CDS", "1393", "1653", "3", "putative holin", "similar to Escherichia phage IME11"),
    ("tRNA", "26894", "26821", "", "tRNA-Ile", "predicted by tRNAscan-SE"),
}
_EXAMPLE_COLUMNS = ("Feature Key", "Start", "End", "Gene #", "Product", "Note")


def _sample_text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def has_example_style(ws, row):
    """True if any cell in the row has the template's green-italic styling."""
    for cell in ws[row]:
        if cell.value is not None and cell.font is not None and cell.font.i \
                and cell.fill is not None and cell.fill.fill_type == "solid" \
                and str(cell.fill.fgColor.rgb or "").upper().endswith(EXAMPLE_FILL):
            return True
    return False


def is_example_row(ws, row, headers):
    """True only for the template's sample rows: green-italic styling AND
    values still equal to one of the template's sample rows. Real data typed
    over a sample row keeps the styling but must still be converted.
    `headers` maps header text to column number."""
    if not has_example_style(ws, row):
        return False
    vals = []
    for name in _EXAMPLE_COLUMNS:
        col = headers.get(name)
        vals.append("" if col is None else _sample_text(ws.cell(row=row, column=col).value))
    return tuple(vals) in EXAMPLE_ROW_VALUES


def read_features(ws, warnings=None):
    """Reads the v2 Features sheet schema (no explicit Strand column — strand
    is inferred from Start/End order; no source rows — source always comes
    from Record Info)."""
    header_row = 2
    headers = {}
    for cell in ws[header_row]:
        if cell.value:
            headers[str(cell.value).strip()] = cell.column
    required = ["Feature Key", "Start", "End"]
    for r in required:
        if r not in headers:
            raise ConversionError(f"Features sheet is missing required column '{r}'.")

    def get(row, name):
        col = headers.get(name)
        if col is None:
            return ""
        v = ws.cell(row=row, column=col).value
        return "" if v is None else (str(v).strip() if not isinstance(v, (int, float)) else v)

    features = []
    for r in range(header_row + 1, ws.max_row + 1):
        fkey = get(r, "Feature Key")
        if not fkey or str(fkey).strip() == "":
            continue
        if is_example_row(ws, r, headers):
            if warnings is not None:
                warnings.append(f"Row {r}: template example row (green italics) skipped - not converted. "
                                f"Delete it, or clear its formatting if it is a real feature.")
            continue
        if warnings is not None and has_example_style(ws, r):
            warnings.append(f"Row {r}: green-italic example formatting but the values were changed - "
                            f"converted as a real feature. Clear the formatting to silence this.")
        note_val = get(r, "Note")
        if isinstance(note_val, str) and note_val.strip().lower().startswith("example row"):
            note_val = ""

        raw_start = get(r, "Start")
        raw_end = get(r, "End")
        strand = "+"
        start, end = raw_start, raw_end
        try:
            s_num, e_num = float(raw_start), float(raw_end)
            if s_num > e_num:
                strand = "-"
                start, end = raw_end, raw_start
        except (TypeError, ValueError):
            pass

        gene_num = get(r, "Gene #")

        rec = {
            "row": r,
            "feature_key": str(fkey).strip(),
            "start": start,
            "end": end,
            "strand": strand,
            "partial5": str(get(r, "Partial 5' end (Y/N)") or "N").strip().upper() == "Y",
            "partial3": str(get(r, "Partial 3' end (Y/N)") or "N").strip().upper() == "Y",
            "gene_num": gene_num,
            "product": get(r, "Product"),
            "protein_id": get(r, "Protein ID (gb only)"),
            "transl_table": get(r, "transl_table"),
            "codon_start": get(r, "Codon Start"),
            "note": note_val,
            "db_xref": get(r, "db_xref (gb only)"),
            "other": get(r, "Other Qualifiers (gb only, key=value|key=value)"),
        }
        features.append(rec)
    return features


def parse_other_qualifiers(text):
    pairs = []
    if not text:
        return pairs
    for chunk in str(text).split("|"):
        chunk = chunk.strip()
        if not chunk:
            continue
        if "=" in chunk:
            k, v = chunk.split("=", 1)
            pairs.append((k.strip(), v.strip()))
        else:
            pairs.append((chunk, None))
    return pairs


def read_sequence_sheet(wb, warnings):
    """Sequence lives on its own sheet (column A, from row 2 down, one chunk
    per cell) because Excel caps a single cell at ~32,767 characters, which
    real genomes routinely exceed."""
    if "Sequence" not in wb.sheetnames:
        raise ConversionError("Workbook has no 'Sequence' sheet.")
    ws = wb["Sequence"]
    chunks = []
    headers = 0
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        v = row[0].value
        if v:
            for line in str(v).splitlines():
                if line.strip().startswith(">"):
                    headers += 1    # a pasted FASTA header is a label, not sequence
                    continue
                chunks.append(line.strip())
    if headers:
        warn(f"The 'Sequence' sheet has {headers} FASTA header line(s) (starting with '>') — left out of the "
             f"sequence." + (" This workbook holds one record; the sequences after each header were joined."
                             if headers > 1 else ""), warnings)
    raw = "".join(chunks)
    if not raw:
        raise ConversionError("The 'Sequence' sheet has no sequence data in column A (starting row 2).")
    seq = re.sub(r"[\s\d]", "", raw).upper()
    bad = set(seq) - IUPAC_NT
    if bad:
        warn(f"Sequence contains unexpected characters (kept as-is): {sorted(bad)}", warnings)
    if not seq:
        raise ConversionError("The 'Sequence' sheet has no valid nucleotide characters.")
    return seq


def build_genbank(record, features, seq, warnings):
    name = record.get("Locus/Sequence Name", "") or "SEQ1"
    definition = record.get("Definition", "") or "."
    organism = record.get("Organism", "") or "Unclassified organism"
    mol_type_label = record.get("Molecule Type", "") or "genomic DNA"
    topology = (record.get("Topology", "") or "linear").lower()
    division_raw = record.get("Division", "") or "UNA - unannotated"
    division = division_raw.split(" - ")[0].strip()[:3].upper()
    accession = record.get("Accession", "") or name
    strain = record.get("Strain", "")
    isolate = record.get("Isolate", "")
    coll_date = record.get("Collection Date", "")
    country = record.get("Country", "")
    comment = record.get("Comment", "")

    check_locus_name(name, warnings)
    duplicate_gene_numbers(features, VALID_FEATURE_KEYS - {"source"}, warnings)

    length = len(seq)
    today = datetime.date.today().strftime("%d-%b-%Y").upper()

    lines = []
    lines.append(format_locus_line(name, length, mol_type_label, topology, division, today))
    lines.extend(wrap_header_field("DEFINITION", definition))
    lines.extend(wrap_header_field("ACCESSION", accession))
    lines.append(("VERSION" + " " * 12)[:12] + f"{accession}.1")
    lines.append(("KEYWORDS" + " " * 12)[:12] + ".")
    lines.extend(wrap_header_field("SOURCE", organism))
    lines.extend(wrap_header_field("  ORGANISM", organism))
    lines.append(" " * 12 + "Unclassified.")
    lines.append(("REFERENCE" + " " * 12)[:12] + f"1  (bases 1 to {length})")
    lines.extend(wrap_header_field("  AUTHORS", "."))
    lines.extend(wrap_header_field("  TITLE", "Direct Submission"))
    lines.extend(wrap_header_field(
        "  JOURNAL",
        f"Submitted ({today}) to GenBank. Generated with a spreadsheet-to-GenBank "
        f"conversion pipeline; replace this reference with a real citation before submission."))
    if comment:
        lines.extend(wrap_header_field("COMMENT", comment))

    lines.append("FEATURES             Location/Qualifiers")

    # The v2 Features sheet has no 'source' rows (BankIt collects that
    # separately) — always build the source feature from Record Info.
    auto_source = {
        "row": None, "feature_key": "source", "start": 1, "end": length, "strand": "+",
        "partial5": False, "partial3": False, "gene_num": "", "product": "", "protein_id": "",
        "transl_table": "", "codon_start": "", "note": "", "db_xref": "", "other": "",
    }

    # Every CDS in a real GenBank record has a paired 'gene' feature (same
    # location) written immediately before it, carrying just the locus_tag —
    # confirmed against the published record this converter was checked
    # against (82 CDS, 82 gene, one-to-one). The Features sheet only asks for
    # one row per CDS, so auto-generate the matching gene feature here, the
    # same way xlsx_to_feature_table.py already does for the raw feature table.
    expanded = []
    for feat in features:
        if feat["feature_key"] == "CDS":
            gene_feat = dict(feat)
            gene_feat["feature_key"] = "gene"
            gene_feat["product"] = ""
            gene_feat["protein_id"] = ""
            gene_feat["transl_table"] = ""
            gene_feat["codon_start"] = ""
            gene_feat["note"] = ""
            gene_feat["db_xref"] = ""
            gene_feat["other"] = ""
            if feat.get("gene_num") in ("", None):
                warn(f"Row {feat['row']}: CDS has no Gene # — paired gene feature written without a locus_tag.",
                     warnings)
            gene_feat["gene_num_checked"] = True   # the CDS row itself reports a bad Gene #
            expanded.append(gene_feat)
        expanded.append(feat)

    ordered = [auto_source] + expanded

    for feat in ordered:
        key = feat["feature_key"]
        if key == "source":
            pass  # always valid, built internally
        elif key not in VALID_FEATURE_KEYS:
            warn(f"Row {feat['row']}: unrecognized feature key '{key}' — skipped.", warnings)
            continue
        try:
            start = int(float(feat["start"]))
            end = int(float(feat["end"]))
        except (TypeError, ValueError):
            warn(f"Row {feat['row']}: {key} has non-numeric Start/End — skipped.", warnings)
            continue
        if start < 1 or end > length or start > end:
            warn(f"Row {feat['row']}: {key} location {start}..{end} is out of range for a "
                 f"{length}-bp sequence, or Start > End — check this row.", warnings)

        loc = build_location(start, end, feat["strand"], feat["partial5"], feat["partial3"])
        lines.extend(format_feature_line(key, loc))

        region = seq[start - 1:end]
        if feat["strand"] == "-":
            region = reverse_complement(region)

        gp_label = None
        locus_tag = None
        if key != "source":
            n = parse_gene_number(feat.get("gene_num", ""), feat["row"],
                                  [] if feat.get("gene_num_checked") else warnings)
            if n is not None:
                locus_tag = f"{name}_gp{n}"
                gp_label = f"gp{n}"

        quals = []
        if key == "source":
            quals.append(("organism", organism))
            quals.append(("mol_type", mol_type_label))
            if strain:
                quals.append(("strain", strain))
            if isolate:
                quals.append(("isolate", isolate))
            if country:
                quals.append(("country", country))
            if coll_date:
                quals.append(("collection_date", coll_date))
        else:
            if locus_tag:
                quals.append(("locus_tag", locus_tag))
            # A valid flat file has exactly one /product per feature. In the
            # raw feature-table format a second "product" line (the gp#
            # label) is legal shorthand, but NCBI's own processing folds it
            # into /note when generating the flatfile — confirmed against a
            # real published record (PQ613263): /note="<original note>; gp1"
            # or just /note="gp1" when there was no original note. Match
            # that here rather than emitting a second /product qualifier.
            note_text = feat["note"] or ""
            if key == "CDS" and gp_label:
                note_text = f"{note_text}; {gp_label}" if note_text else gp_label
            if key == "CDS":
                # Qualifier order (note, codon_start, transl_table, product,
                # protein_id) matches the order used in the real published
                # record this converter was validated against (PQ613263).
                if note_text:
                    quals.append(("note", note_text))
                tt = feat["transl_table"] or "11"
                cs = parse_codon_start(feat["codon_start"], feat["row"], warnings)
                if not feat["product"]:
                    warn(f"Row {feat['row']}: CDS has no Product — GenBank/BankIt requires one; "
                         f"add a product before submitting.", warnings)
                quals.append(("codon_start", cs, True))    # True = no quotes (numeric)
                quals.append(("transl_table", tt, True))
                quals.append(("product", feat["product"] or "hypothetical protein"))
                if feat["protein_id"]:
                    quals.append(("protein_id", feat["protein_id"]))
            elif key in ("tRNA", "rRNA"):
                # product before note, matching the published record's order
                if feat["product"]:
                    quals.append(("product", feat["product"]))
                if note_text:
                    quals.append(("note", note_text))
            else:
                # misc_feature allows /product in INSDC, and the feature
                # table output already writes it, so don't drop it here.
                if key == "misc_feature" and feat["product"]:
                    quals.append(("product", feat["product"]))
                if note_text:
                    quals.append(("note", note_text))
            if feat["db_xref"]:
                quals.append(("db_xref", feat["db_xref"]))

        for extra_k, extra_v in parse_other_qualifiers(feat["other"]):
            if extra_v not in (None, "") and extra_k in UNQUOTED_QUALIFIERS:
                quals.append((extra_k, extra_v, True))
            else:
                quals.append((extra_k, extra_v))

        for q in quals:
            if len(q) == 3 and q[2] is True:
                k, v, _ = q
                lines.extend(format_qualifier(k, v, quoted=False))
            else:
                k, v = q[0], q[1]
                lines.extend(format_qualifier(k, v))

        tt_str = str(feat["transl_table"] or "11").strip()
        try:
            tt_str = str(int(float(tt_str)))   # 11.0 -> "11"
        except ValueError:
            pass
        if key == "CDS" and tt_str not in START_CODONS_BY_TABLE:
            # CODON_TABLE is the standard code (tables 1 and 11 share it).
            # Other tables reassign codons (table 4: TGA = Trp), so a
            # translation from it would be wrong; leave it out instead.
            warn(f"Row {feat['row']} CDS: transl_table {tt_str} is not supported for /translation "
                 f"(only 1 and 11) — /translation left out; NCBI computes it on submission.", warnings)
        elif key == "CDS":
            protein = translate_cds(region, parse_codon_start(feat["codon_start"], feat["row"], []),
                                     warnings, f"Row {feat['row']} CDS",
                                     partial5=feat.get("partial5", False),
                                     transl_table=tt_str)
            if protein:
                lines.extend(format_qualifier("translation", protein, is_translation=True))

    lines.append("ORIGIN")
    for i in range(0, length, 60):
        pos = i + 1
        # GenBank flat files show every molecule, RNA included, in the DNA
        # alphabet (NCBI mRNA records read "acgt"), so write u as t.
        chunk = seq[i:i + 60].lower().replace("u", "t")
        groups = [chunk[g:g + 10] for g in range(0, len(chunk), 10)]
        lines.append(f"{pos:>9} " + " ".join(groups))
    lines.append("//")

    return "\n".join(lines) + "\n"


def convert(xlsx_path, out_path):
    warnings = []
    wb = load_workbook(xlsx_path, data_only=True)
    if "Record Info" not in wb.sheetnames:
        raise ConversionError("Workbook has no 'Record Info' sheet.")
    if "Features" not in wb.sheetnames:
        raise ConversionError("Workbook has no 'Features' sheet.")

    record = read_record_info(wb["Record Info"])
    features = read_features(wb["Features"], warnings)
    seq = read_sequence_sheet(wb, warnings)

    gb_text = build_genbank(record, features, seq, warnings)

    # Compare file identities, not spellings: aliases and links can name the workbook.
    try:
        same_file = os.path.samefile(xlsx_path, out_path)
    except FileNotFoundError:
        same_file = False  # A new output file has no identity to compare.
    if same_file:
        raise ConversionError(f"refusing to overwrite the input file ({xlsx_path}). "
                              "Choose a different output file.")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(gb_text)

    return gb_text, warnings


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 xlsx_to_genbank.py input.xlsx [output.gb]")
        sys.exit(1)
    xlsx_path = sys.argv[1]
    if len(sys.argv) > 2:
        out_path = sys.argv[2]
    else:
        out_path = re.sub(r"\.xlsx$", "", xlsx_path, flags=re.IGNORECASE) + ".gb"
    try:
        gb_text, warnings = convert(xlsx_path, out_path)
    except ConversionError as e:
        print(f"ERROR: {e}")
        sys.exit(1)

    print(f"Wrote {out_path}")
    if warnings:
        print(f"\n{len(warnings)} warning(s):")
        for w in warnings:
            print(f"  - {w}")
    else:
        print("No warnings.")


if __name__ == "__main__":
    main()
