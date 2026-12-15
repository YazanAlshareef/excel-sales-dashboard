"""Builds the workbook into a temp folder and checks its structure. Run: python -m pytest"""
import re
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
SHEETS = ["Dashboard", "Summary", "Clean", "Cleaning Log", "Raw", "Calc", "Lists"]
FUNCTIONS = r"[A-Z][A-Z0-9.]*\("  # SUMIFS( etc.


@pytest.fixture(scope="module")
def wb(tmp_path_factory):
    out = tmp_path_factory.mktemp("build") / "stage1.xlsx"
    r = subprocess.run([sys.executable, str(ROOT / "scripts" / "build_workbook.py"), str(out)],
                       capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    return load_workbook(out)


def formulas(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    yield ws.title, c.coordinate, c.value


def names_in(formula):
    """Bare identifiers in a formula: defined names, not functions, cells, columns or sheets."""
    f = re.sub(r'"[^"]*"', '""', formula)  # drop string literals
    f = re.sub(r"'[^']*'!", "S!", f)  # drop quoted sheet names like 'Cleaning Log'!
    f = re.sub(FUNCTIONS, "(", f)
    found = re.findall(r"(?<![A-Za-z0-9_$!.])([A-Za-z_][A-Za-z0-9_.]*)(?![A-Za-z0-9_!])", f)
    return {t for t in found if not re.fullmatch(r"\$?[A-Z]{1,3}\$?\d*", t) and t not in ("TRUE", "FALSE")}


def test_sheets_in_order(wb):
    assert wb.sheetnames == SHEETS


def test_row_counts_match_cleaning(wb):
    # header row + 8495 raw, 8335 clean, 4545 log entries (see test_sample_rule_counts_match_readme)
    assert wb["Raw"].max_row == 8496
    assert wb["Clean"].max_row == 8336
    assert wb["Cleaning Log"].max_row >= 4546
    assert wb["Cleaning Log"]["A4546"].value == 4545 and wb["Cleaning Log"]["A4547"].value is None


def test_every_name_used_in_a_formula_is_defined(wb):
    defined = set(wb.defined_names.keys())
    used: dict[str, str] = {}
    for sheet, cell, f in formulas(wb):
        for n in names_in(f):
            used.setdefault(n, f"{sheet}!{cell}")
    missing = {n: where for n, where in used.items() if n not in defined}
    assert not missing, f"undefined names (would show #NAME? in Excel): {missing}"
    assert {"SelCountry", "cRevenue", "CritMonth", "cOrderFlag"} <= set(used)


def test_defined_names_point_at_real_sheets(wb):
    for n, dn in wb.defined_names.items():
        sheet = dn.attr_text.split("!")[0].strip("'")
        assert sheet in SHEETS, f"{n} -> {dn.attr_text}"


def test_named_columns_cover_every_clean_row(wb):
    assert wb.defined_names["cRevenue"].attr_text == "Clean!$K$2:$K$8336"
    assert wb["Clean"].tables["tblClean"].ref == "A1:N8336"


def test_dashboard_dropdowns_and_charts(wb):
    ws = wb["Dashboard"]
    lists = sorted(dv.formula1 for dv in ws.data_validations.dataValidation)
    assert lists == ["=lstCountry", "=lstCust", "=lstMetric", "=lstMonth"]
    assert all(f[1:] in wb.defined_names for f in lists)
    assert len(ws._charts) == 4  # openpyxl has no public chart list


def test_name_parser():
    assert names_in('=SUMIFS(cRevenue,cType,"Sale",cCountry,CritCountry)') == {"cRevenue", "cType", "cCountry", "CritCountry"}
    assert names_in("=COUNTA(Raw!A:A)-1") == set()
    assert names_in("=COUNTA('Cleaning Log'!A:A)") == set()
    assert names_in("=INDEX($B$6:$B$20,MATCH($B$40,$A$6:$A$20,0))") == set()


def test_charts_have_quiet_titles_and_light_gridlines(tmp_path):
    """Titles must not overlay the plot, and gridlines are light grey (a regression from black lines)."""
    import zipfile
    out = tmp_path / "stage1.xlsx"
    r = subprocess.run([sys.executable, str(ROOT / "scripts" / "build_workbook.py"), str(out)],
                       capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    with zipfile.ZipFile(out) as z:
        charts = [n for n in z.namelist() if n.startswith("xl/charts/chart")]
        assert len(charts) == 4
        for n in charts:
            xml = z.read(n).decode()
            assert re.search(r'<overlay val="0"\s*/>', xml), n
            assert "D9D9D9" in xml, n


def test_text_cell_never_becomes_formula(tmp_path):
    sys.path.insert(0, str(ROOT / "scripts"))
    from build_workbook import text_cell
    from openpyxl import Workbook

    book = Workbook()
    ws = book.worksheets[0]
    for i, v in enumerate(["=1+1", "+SUM(A1)", "-2", "@x", "plain"], start=1):
        text_cell(ws, i, 1, v)
    assert [ws.cell(i, 1).data_type for i in range(1, 6)] == ["s"] * 5
    p = tmp_path / "t.xlsx"
    book.save(p)
    back = load_workbook(p).worksheets[0]
    assert back["A1"].value == "=1+1"
    assert back["A1"].data_type == "s"


def test_committed_workbook_has_no_macros_or_external_links():
    import zipfile

    names = zipfile.ZipFile(ROOT / "excel-sales-dashboard.xlsx").namelist()
    bad = [n for n in names if re.search(r"vbaProject|externalLink|activeX|connections|embeddings", n)]
    assert bad == []
