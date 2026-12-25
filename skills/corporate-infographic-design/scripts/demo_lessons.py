#!/usr/bin/env python3
"""Worked example of the lesson recipes: "How a computer finds and runs things", 7 slides,
and "How the heart works", 4 slides on one drawing that comes back with another part lit up.

    python scripts/demo_lessons.py --seed 12 --out lesson.pptx
    python scripts/demo_lessons.py --topic heart --out heart.pptx
"""
from __future__ import annotations

import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import lessons as le  # noqa: E402
import recipes as rc  # noqa: E402
import style_dna as sd  # noqa: E402

SEARCH = """int find(int list[], int size, int value) {
    int first = 0, last = size - 1;
    while (first <= last) {
        int middle = (first + last) / 2;
        if (list[middle] == value)
            return middle;
        if (list[middle] > value)
            last = middle - 1;
        else
            first = middle + 1;
    }
    return -1;    // not in the list
}"""


def build(S, out: str) -> str:
    d = rc.Deck(S, footer="Programming 101", topic="computer programming", kind="lesson")
    le.system(d, "Inside a computer", "Every device talks to", "the processor and its memory",
              ["Keyboard", "Mouse", "Scanner", "Camera"],
              [("Processor (CPU)", "Runs the program, one instruction after another", "cpu"),
               ("Main memory (RAM)", "Holds the program and its data until the power goes off", "memory")],
              [("Computer screen", "screen"), "Printer"],
              store=("Hard drive", "Keeps data when the power is off"),
              notes="A keyboard never writes to the screen by itself: every key press passes through the processor.")
    le.pipeline(d, "From text to program", "Three tools turn your text", "into a program that runs",
                [("hello.cpp", "The code you type", "#include\n<iostream>\nint main()\n{ ... }"),
                 ("Preprocessor", "Pastes in the files named by #include"),
                 ("Full source", "Your code plus the library text", "ostream ...\ncout ...\nint main()\n{ ... }"),
                 ("Compiler", "Translates each statement for the machine"),
                 ("hello.o", "Machine code with open ends", "01001000\n11100101\n00101101\n10110010"),
                 ("Linker", "Connects the library code"),
                 ("hello", "A program you can start", "$ ./hello\nHello!")],
                insight="An error in any step stops all the steps after it.")
    le.narrowing(d, "Binary search", "Ten comparisons are enough", "to search 1,000 sorted items",
                 [1000, 500, 250, 125, 62, 31, 15, 7, 3, 1], ("10", "comparisons at most with binary search"),
                 facts=[("500", "on average when you check one by one"), ("1,000", "when the item is not there")],
                 axis="Comparison number, with the items still to search above each bar", insight="The catch: the list must be sorted",
                 notes="Every comparison drops half of what is left: 1,000 halves down to nothing in 10 comparisons.")
    le.code(d, "Binary search in C++", "The whole search fits", "in one short loop", SEARCH,
            [(4, "Look in the middle", "Halfway between the first and the last item still in play."),
             ((7, 8), "Too big? Drop the right half", "Everything after the middle is bigger still."),
             ((9, 10), "Too small? Drop the left half", "The search goes on with what is left."),
             (12, "Nothing left", "The loop has ended: the value is not in the list.")], name="find.cpp")
    le.flows(d, "Choosing a loop", "Only the loop that tests last", "always runs at least once",
             [dict(name="while", code=True, steps=["Test?", "Body"], back=0, exit=0, figure="0", figure_label="runs at least",
                   note="Tests before the body, so the body may never run."),
              dict(name="do-while", code=True, steps=["Body", "Test?"], back=0, exit=1, figure="1", figure_label="run at least",
                   note="Tests after the body, so the first run is certain."),
              dict(name="for", code=True, steps=["Set up", "Test?", "Body", "Update"], back=1, exit=1, figure="0", figure_label="runs at least",
                   note="Counts by itself. Best for a known number of runs.")], lead=1)
    le.states(d, "The stack", "The last plate on", "is the first one off",
              [("start", "", "top = 0"), ("push('A')", "A", "top = 1"), ("push('B')", "AB", "top = 2"), ("push('C')", "ABC", "top = 3"),
               ("pop()", "AB", "top = 2"), ("pop()", "A", "top = 1"), ("pop()", "", "top = 0")], capacity=3,
              phases=[(1, 3, "Push adds at the top"), (4, 6, "Pop removes from the top")])
    le.tree(d, "Walking a binary tree", "Three ways to read a tree differ", "in when they read the node itself",
            (50, [(30, [20, None]), (70, [60, None])]),
            orders=[("Preorder", "node, left, right", [50, 30, 20, 70, 60]), ("Inorder", "left, node, right", [20, 30, 50, 60, 70]),
                    ("Postorder", "left, right, node", [20, 30, 60, 70, 50])], empty=True,
            notes="Inorder reads a search tree in sorted order.")
    return d.save(out)


def build_heart(S, out: str) -> str:
    d = rc.Deck(S, footer="Biology 9", topic="how the heart works", kind="lesson")
    rc.cover(d, "How does the heart", "keep blood moving?", "Biology 9: circulation", figure=("70", "beats a minute at rest"),
             notes="Ask the class to find their pulse and count for 15 seconds, then multiply by four.")
    le.anatomy(d, "Inside the heart", "Two pumps sit side by side", "in one muscle", "heart",
               [("right atrium", "Collects blood coming back from the body"), ("right ventricle", "Pushes blood to the lungs"),
                ("left atrium", "Collects oxygen-rich blood from the lungs"), ("left ventricle", "The thickest wall: pushes blood round the body"),
                ("valves", "One-way doors that stop blood running back"), ("aorta", "The main artery out to the body")],
               key=[("right atrium", "Low in oxygen"), ("left atrium", "Rich in oxygen")],
               notes="Left and right are the body's own: the heart's right side is on the left of the picture.")
    le.anatomy(d, "The right side", "The right side sends blood", "to the lungs for oxygen", "heart",
               [("veins from the body", "Blood arrives", "It has given its oxygen to the body"), ("right atrium", "The atrium fills", "Then it squeezes the blood down"),
                ("right ventricle", "The ventricle pumps", "The valve above it shuts behind the blood"), ("lung artery", "Off to the lungs", "Blood drops carbon dioxide and picks up oxygen")],
               focus=["veins from the body", "right atrium", "right ventricle", "lung artery"], steps=True,
               notes="Trace the path with a finger before showing the numbers.")
    le.anatomy(d, "The left side", "The left side sends oxygen", "to every part of the body", "heart",
               [("veins from the lungs", "Oxygen arrives", "Bright red blood returns from the lungs"), ("left atrium", "The atrium fills", "Both atria squeeze at the same moment"),
                ("left ventricle", "The strongest pump", "Its wall is the thickest, because its road is the longest"), ("aorta", "Out to the body", "Branches reach the head, the arms and the legs")],
               focus=["veins from the lungs", "left atrium", "left ventricle", "aorta"], steps=True,
               notes="Exercise: which side would you expect to have the thicker wall, and why?")
    return d.save(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--seed", type=int, default=12)
    ap.add_argument("--out", default="lesson.pptx")
    ap.add_argument("--topic", choices=("computer", "heart"), default="computer")
    a = ap.parse_args(argv)
    print((build_heart if a.topic == "heart" else build)(sd.roll_style(seed=a.seed), a.out))


if __name__ == "__main__":
    main()
