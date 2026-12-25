"""Version 10: with a deck kit the number recipes build the slide around the kit's objects, in English and Arabic, and pass QA."""
import sys
import tempfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402
from qa_check import run_qa  # noqa: E402


def _kit(folder: Path) -> dict:
    """Plain transparent stand-ins: a long bus, a tall charger, a wide battery, a person cut at the waist."""
    from PIL import Image, ImageDraw
    out = {}
    for name, (w, hgt), cut in (("bus", (900, 420), False), ("charger", (300, 700), False), ("battery", (800, 300), False), ("driver", (500, 620), True)):
        im = Image.new("RGBA", (w, hgt), (0, 0, 0, 0))
        g = ImageDraw.Draw(im)
        g.rounded_rectangle((10, 10, w - 10, hgt - (0 if cut else 10)), radius=40, fill=(40, 120, 90, 255))
        g.rectangle((40, 40, w - 40, hgt // 2), fill=(230, 235, 240, 255))
        p = folder / f"{name}.png"
        im.save(p)
        out[name if not cut else "bus driver"] = str(p)
    return out


@pytest.mark.parametrize("seed,arabic", [(5, False), (12, False), (31, True)])
def test_kit_layouts_pass_qa(tmp_path, seed, arabic):
    d = rc.Deck(sd.roll_style(seed=seed), footer="حافلات المدينة" if arabic else "City buses", topic="electric bus", kit=_kit(tmp_path))
    if arabic:
        rc.compare(d, "الكلفة", "الحافلة الكهربائية", "أرخص بـ40%", [("حافلة ديزل", 1.05, "1.05 يورو"), ("حافلة كهربائية", 0.62, "0.62 يورو")], delta=("2.6 مليون يورو", "توفير سنوي"))
        rc.equation(d, "المال", "أربعون حافلة", "توفر 2.6 مليون", [("40", "حافلة"), ("0.43 يورو", "لكل كم")], ("2.6 مليون يورو", "كل عام"))
    else:
        rc.compare(d, "Cost", "An electric bus costs", "40% less to run", [("Diesel bus", 1.05, "EUR 1.05", "a km"), ("Electric bus", 0.62, "EUR 0.62", "a km")], delta=("EUR 2.6M", "saved a year"))
        rc.compare(d, "Charge", "The charger works", "while the city sleeps", [("Bus on the road", 16, "16 hours"), ("Charger at the depot", 6, "6 hours"), ("Bus driver checks", 2, "2 hours")])
        rc.equation(d, "Money", "Forty buses save", "EUR 2.6M a year", [("40", "electric buses"), ("150,000 km", "a bus each year"), ("EUR 0.43", "saved a km")], ("EUR 2.6M", "saved every year"))
        rc.scale(d, "Range", "One charge covers", "the longest line", [(280, "280 km", "one night charge"), (210, "210 km", "longest line"), (140, "140 km", "average line")], limit=280)
        rc.share(d, "Cost", "Fuel is half", "of what a bus costs", [("Fuel", 50), ("Repairs", 30), ("Tyres", 20)])
        rc.risks(d, "Risks", "Three risks could", "slow the change", [("Late grid line", "No power for the charger", "Order it in January"), ("Bus driver training", "Range drops", "Two days each"), ("Battery ageing", "Below 80% in year eight", "Ten-year guarantee")])
        rc.route(d, "Line", "The first bus", "passes the hospital", [("Harbour", "First stop", "Km 0"), ("Old town", "Narrow streets", "Km 4"), ("Hospital", "4,000 visitors", "Km 7")])
    names = " ".join(sp.name for s in d.prs.slides for sp in s.shapes if sp.name.startswith("Infographic_"))
    looks = ("compare_ride", "equation_bill") if arabic else ("compare_ride", "equation_bill", "scale_road", "risk_strips")
    assert all(q in names or q == "compare_ride" and "compare_plinths" in names for q in looks), names
    with tempfile.TemporaryDirectory() as td:
        bad = [i for i in run_qa(d.save(str(Path(td) / "k.pptx")))["issues"] if i["severity"] == "ERROR" and i["category"] not in ("no_numbers", "reused_image")]
    assert not bad, bad[:3]


def test_title_names_the_lead():
    assert rc._named([("March 2027",), ("June 2027",), ("December 2027",)], "First night", "in June 2027") == 1
    assert rc._named([("Diesel bus",), ("Electric bus",)], "An electric bus costs", "less") == 1
    assert rc._named([("2016",), ("2019",)], "The press came first", "") is None


def test_a_fresh_object_carries_shares_and_routes(tmp_path):
    """The bus has not been seen yet: the share is the bus cut to scale, the route is driven by it."""
    d = rc.Deck(sd.roll_style(seed=12), footer="City buses", topic="electric bus", kit=_kit(tmp_path))
    rc.share(d, "Cost", "Fuel is half", "of what a bus costs", [("Fuel", 50), ("Repairs", 30), ("Tyres", 20)])
    rc.route(d, "Line", "The first bus", "passes the hospital", [("Harbour", "First stop", "Km 0"), ("Old town", "Narrow streets", "Km 4"), ("Hospital", "4,000 visitors", "Km 7")])
    names = " ".join(sp.name for s in d.prs.slides for sp in s.shapes)
    assert "share_slices" in names and "route_drive" in names, names
    with tempfile.TemporaryDirectory() as td:
        bad = [i for i in run_qa(d.save(str(Path(td) / "k.pptx")))["issues"] if i["severity"] == "ERROR" and i["category"] not in ("no_numbers", "reused_image")]
    assert not bad, bad[:3]
