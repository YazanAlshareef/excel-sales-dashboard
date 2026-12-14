"""The pandas overview must agree with the figures the README and Dashboard show (all filters on All)."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from overview import overview  # noqa: E402


def test_kpis_match_the_dashboard():
    o = overview()
    assert round(o["net"]) == 171346
    assert round(o["sales"]) == 174384
    assert round(o["returns"]) == -3038
    assert o["orders"] == 302
    assert round(o["aov"], 2) == 577.43
    assert round(o["return_rate"], 3) == 0.017


def test_chart_tables_match_the_dashboard():
    o = overview()
    assert list(o["monthly"].index)[0] == "2010-12" and len(o["monthly"]) == 13
    assert round(o["monthly"].revenue.max()) == 30624
    assert o["products"].iloc[0].desc == "REGENCY CAKESTAND 3 TIER"
    assert len(o["products"]) == 10
    assert list(o["countries"].index)[:3] == ["Netherlands", "Switzerland", "France"]
    assert "United Kingdom" not in o["countries"].index
