"""Summarizes the KoNet user study.

Input: the "sessions" and "answers" sheets of the collecting spreadsheet saved as CSV (File > Download > CSV), or
session JSON files downloaded from the page when no collector was set.
Only sessions that passed both attention checks count. For each rival and each question it reports the share of
pairs where our video was preferred / judged the same / the rival was preferred, the mean preference toward ours on the
-2..+2 scale, and a 95% interval from resampling participants (4,000 draws).

Usage:
  python analyze.py --sessions sessions.csv --answers answers.csv
  python analyze.py --json results/*.json
"""
from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from pathlib import Path

import numpy as np

RIVALS = {"latentsync": "LatentSync 1.5", "ditto": "Ditto (공식 가중치)", "videoretalking": "VideoReTalking", "musetalk": "MuseTalk 1.5"}


def load(args) -> tuple[list[dict], list[dict]]:
    if args.json:
        sessions, answers = [], []
        for name in args.json:
            data = json.loads(Path(name).read_text("utf-8"))
            sessions.append({k: data[k] for k in ("session", "native", "device", "checks_passed", "checks")})
            answers += [{**a, "session": data["session"]} for a in data["answers"]]
        return sessions, answers
    read = lambda path: list(csv.DictReader(open(path, encoding="utf-8-sig")))  # noqa: E731
    return read(args.sessions), read(args.answers)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--sessions")
    parser.add_argument("--answers")
    parser.add_argument("--json", nargs="*")
    parser.add_argument("--native-only", action="store_true", help="only participants whose first language is Korean")
    args = parser.parse_args()
    sessions, answers = load(args)
    good = {s["session"] for s in sessions if int(s["checks_passed"]) == int(s["checks"]) and (not args.native_only or s["native"] == "yes")}
    print(f"participants: {len(sessions)}, passed both attention checks: {len(good)}")
    rng = np.random.default_rng(1701)
    for question in ("sync", "natural"):
        print(f"\n== {'입 모양과 소리' if question == 'sync' else '자연스러움'}")
        print(f"{'rival':22s} {'pairs':>5}  ours better / same / rival better   mean toward ours [95%]")
        for rival, name in RIVALS.items():
            per = defaultdict(list)
            for a in answers:
                if a["kind"] == "pair" and a["rival"] == rival and a["session"] in good:
                    per[a["session"]].append(float(a[f"{question}_ours"]))
            values = np.array([v for vs in per.values() for v in vs])
            if not len(values):
                continue
            people = list(per)
            draws = [np.mean(np.concatenate([per[p] for p in rng.choice(people, len(people))])) for _ in range(4000)]
            print(f"{name:22s} {len(values):5d}  {np.mean(values > 0):6.1%} / {np.mean(values == 0):6.1%} / {np.mean(values < 0):6.1%}"
                  f"   {values.mean():+.2f} [{np.percentile(draws, 2.5):+.2f}, {np.percentile(draws, 97.5):+.2f}]")


if __name__ == "__main__":
    main()
