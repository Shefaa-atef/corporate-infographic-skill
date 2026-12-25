#!/usr/bin/env python3
"""Worked example of a governance deck: who runs data at an invented hospital group, 3 slides without a business case.

    python scripts/demo_framework.py --seed 12 --out framework.pptx
"""
from __future__ import annotations

import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402


def build(S, out: str) -> str:
    d = rc.Deck(S, footer="Harbour Hospitals  ·  Patient data", topic="patient data", kind="framework")
    rc.operating_model(d, "Operating model", "Wards own patient data,", "the board sets the limits",
                       work=("Daily care", "Ward teams", "record, use and correct patient data on every shift"),
                       directs=[("Direction", "Hospital board", "decides what data may be used for"),
                                ("Standards", "Data office", "writes the rules and keeps the register")],
                       assesses=("Assurance", "Internal audit", "checks a sample of records each month"),
                       supports=("Support", "IT and training", "keep the systems running and teach new staff"),
                       feedback=("Learning", "Quality team", "reports errors and near misses", "Hospital board"),
                       notes="Read from the left: direction flows into daily care, audit looks in from outside, learning returns to the board.")
    rc.handovers(d, "Access requests", "A request for data", "passes four desks",
                 [("Ask", "Researcher", "Purpose and data list"), ("Check", "Data office", "Risk rating"), ("Decide", "Ethics committee", "Approval with conditions"),
                  ("Release", "IT", "Protected copy, logged")], notes="One owner per step; the lane shows who holds the request.")
    rc.scorecard(d, "Third quarter", "Three of five targets met,", "approvals take too long",
                 [("Records complete", "95%", "97%"), ("Staff trained", "100%", "91%"), ("Approval time", "≤10 days", "14 days"),
                  ("Access reviews done", "12", "12"), ("Data incidents", "≤3", "2")], source="Invented example data, Q3 2026", notes="Two misses: training and approval time.")
    return d.save(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--seed", type=int, default=12)
    ap.add_argument("--out", default="framework.pptx")
    a = ap.parse_args(argv)
    print(build(sd.roll_style(seed=a.seed), a.out))


if __name__ == "__main__":
    main()
