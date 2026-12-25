"""Worked example of scripts/recipes.py: an 12-slide proposal built only from recipes (fictional brief:
Harbour City wants to double its cycle-hire network). Every figure is invented for the demo and
labelled as such in the notes; a real deck uses the brief's figures or researched, cited ones.

    python scripts/demo_recipes.py out_dir/ [--seed N]
"""
from __future__ import annotations

import argparse
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402

DEMO = "Demo figures (fictional city)."


def build(out_dir: str, seed=None, material=None) -> str:
    S = sd.roll_style(seed=seed)
    seed = S.seed
    d = rc.Deck(S, footer="Harbour City cycle hire", out_dir=os.path.join(out_dir, f"assets_{seed}"),
                topic="city transport", material=material)
    rc.cover(d, "Double cycle hire", "by summer 2028", "Proposal to the transport committee, March 2027",
             figure=("€4.2M", "two-year investment"), picture="bicycle",
             facts=[("120", "new docks"), ("3.8M", "trips a year by 2028")], notes=DEMO)
    rc.numbers(d, "The demand", "Docks run empty by 8 am", "in four districts",
               [("71%", "Harbourside", 71), ("64%", "Old Town", 64), ("58%", "University", 58), ("49%", "Northgate", 49)],
               insight="Share of docks empty at 8 am. Riders give up when the nearest dock is empty: one in five "
                       "morning searches ends without a bike.",
               source="City cycle-hire trip data 2024-2026 (demo)", notes=DEMO)
    rc.numbers(d, "What it costs", "Every empty dock", "loses paying riders",
               [("€1.1M", "fares lost in 2026 because no bike was available"), ("380k", "trips abandoned at an empty dock"),
                ("1 in 5", "morning searches that end without a bike"), ("€2.90", "average fare per lost trip")],
               insight="Lost fares alone would pay back the plan in under four years.",
               source="Fare and search data 2026 (demo)", notes=DEMO)
    rc.share(d, "Who rides", "Commuters make", "most trips", [("Commuters", 58, "to work or study"),
             ("Leisure", 27, "weekends and evenings"), ("Errands", 15, "shops and appointments")],
             center="58%", center_sub="commute trips",
             insight="Peak demand is a commuting problem, so new docks go next to stations and offices first.",
             source="Rider survey, n = 2,400 (demo)", notes=DEMO)
    rc.around(d, "Why riders leave", "Four small failures", "cost 380,000 trips a year", "smartphone", [
        ("No bike nearby", "Docks are empty when commuters set out", "62%"),
        ("No free dock", "Riders circle to end the trip", "11 min"),
        ("Hills", "Northern routes are too steep without assist", "1 in 4"),
        ("Unclear price", "Three tariffs for the same ride", "3")],
        source="Exit survey of lapsed riders, n = 1,150 (demo)", notes=DEMO)
    rc.process(d, "The plan", "Four moves", "add 120 docks", [
        ("Map the gaps", "Trip data and empty-dock alerts show where to add docks", "6 weeks"),
        ("Pilot e-bikes", "300 e-bikes in the hilly north", "+18% trips"),
        ("Add 120 docks", "Next to stations, campuses and offices", "€2.6M"),
        ("Rebalance smarter", "Night vans move bikes before the peak", "-40% empty")],
        source="Programme plan (demo)", notes=DEMO)
    rc.today_vs_target(d, "What changes", "Fewer empty docks,", "more trips", [
        ("Empty docks at 8 am", 62, 15, 100, "62%", "15%"),
        ("Annual trips (M)", 1.9, 3.8, 4, "1.9M", "3.8M"),
        ("Docks within 300 m of home", 41, 70, 100, "41%", "70%")],
        insight="Every target is measured monthly from the dock sensors already in place.",
        source="Targets for summer 2028 (demo)", notes=DEMO)
    rc.growth(d, "The money", "Spend peaks in 2027,", "then running costs fall", ["2026", "2027", "2028"],
              ["Docks", "E-bikes", "Operations"], [[0.2, 0.1, 0.4], [1.8, 0.6, 0.5], [0.6, 0.2, 0.3]], unit="€M",
              forecast_from=1, source="Budget model (demo)", notes=DEMO)
    rc.payback(d, "The return", "Recovered fares repay", "the plan in four years", 4.2,
               [("Expected: +1.05M a year", 1.05), ("Slow uptake: +0.6M", 0.6), ("Fast uptake: +1.5M", 1.5)],
               years=5, unit="€M", insight="Net of running costs. Even with slow uptake, most of the money is back "
               "within five years.", source="Budget model (demo)", notes=DEMO)
    rc.timeline(d, "Timeline", "Open the first new docks", "in nine months", [
        ("Q2 2027", "Approve and map", "Committee approval, site survey of 120 locations"),
        ("Q3 2027", "Pilot", "300 e-bikes live in the north"),
        ("Q4 2027", "Build", "First 60 docks installed"),
        ("Q2 2028", "Full network", "All 120 docks and night rebalancing")], notes=DEMO)
    rc.risks(d, "Risks", "Three risks,", "each with a fix", [
        ("Planning delays", "Street works need permits", "Bundle sites into two permit rounds", "High"),
        ("Vandalism", "Lost bikes raise costs", "Locked docks and GPS on every bike", "Medium"),
        ("Low uptake", "New docks may sit idle", "Place by trip data, review after 90 days", "Low")], notes=DEMO)
    rc.ask(d, "Approve €4.2M", "to double the network", "Approve the two-year cycle-hire plan and the "
           "first €2.6M for 120 new docks.", [("€4.2M", "over two years"), ("Q2 2027", "start"), ("3.8M", "trips a year by 2028")],
           [("April", "Committee vote"), ("May", "Site survey starts"), ("July", "E-bike pilot live")], notes=DEMO)
    os.makedirs(out_dir, exist_ok=True)
    return d.save(os.path.join(out_dir, f"recipes_seed{seed}.pptx"))


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("out_dir")
    ap.add_argument("--seed", type=int, help="default: a fresh random look")
    ap.add_argument("--seeds", type=int, nargs="*")
    a = ap.parse_args(argv)
    for sd_ in (a.seeds or [a.seed]):
        print(build(a.out_dir, sd_))


if __name__ == "__main__":
    main()
