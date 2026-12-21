#!/usr/bin/env python3
"""
Score the proof-checker against answer keys, to see whether a change made it better or worse.

Each file in answer_key/ names a document and, for each temple in it:
  must_find      problems that really are in the entry (each a regex over the report lines)
  must_not_find  false findings the checker has made before and must not make again

    python score.py                      run proofcheck --ai on every keyed document and score it
    python score.py answer_key/411.json  only this key
    python score.py --report r.txt KEY   score a saved report instead of running the checker

The AI review is cached, so re-scoring an unchanged document costs nothing. After a prompt
change the cache no longer matches and the document is sent again (about Rs 1.5 a temple).
"""
import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
KEY_DIR = HERE / "answer_key"


def run_checker(document):
    """The report text for one document, exactly as the website would produce it."""
    r = subprocess.run([sys.executable, str(HERE / "proofcheck.py"), "--ai", "--no-save", "-v", document],
                       cwd=HERE, capture_output=True, text=True, encoding="utf-8")
    if r.returncode:
        sys.exit(f"proofcheck failed on {document}:\n{r.stderr or r.stdout}")
    return r.stdout


def temple_sections(report):
    """{temple title: its report lines} (findings only, not the AI's removed list)."""
    out, title = {}, None
    for line in report.splitlines():
        m = re.match(r"Temple: (.+)", line)
        if m:
            title = m.group(1).strip()
            out[title] = []
        elif title and re.match(r"  \[(ERROR|WARN|OK|INFO)\]", line):
            out[title].append(line)
    return out


def score(key, report):
    sections = temple_sections(report)
    found = missed = false = 0
    for title, k in key["temples"].items():
        lines = sections.get(title)
        print(f"\n{title}")
        if lines is None:
            print("  (temple not found in the report)")
            missed += len(k["must_find"])
            continue
        for item in k["must_find"]:
            hit = next((l for l in lines if re.search(item["pattern"], l)), None)
            found += bool(hit)
            missed += not hit
            print(f"  {'FOUND ' if hit else 'MISSED'}  {item['name']}")
        for item in k["must_not_find"]:
            hit = next((l for l in lines if re.search(item["pattern"], l)), None)
            if hit:
                false += 1
                print(f"  FALSE   {item['name']}\n          {hit.strip()[:150]}")
        print(f"  ({len(lines)} report lines in all)")
    return found, missed, false


def main():
    ap = argparse.ArgumentParser(description="Score the proof-checker against answer keys.")
    ap.add_argument("keys", nargs="*", help="answer key files (default: all in answer_key/)")
    ap.add_argument("--report", help="score this saved report instead of running the checker (one key only)")
    a = ap.parse_args()
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    keys = [Path(k) for k in a.keys] or sorted(KEY_DIR.glob("*.json"))
    if a.report and len(keys) != 1:
        sys.exit("--report needs exactly one answer key")
    total = [0, 0, 0]
    for path in keys:
        key = json.loads(path.read_text(encoding="utf-8"))
        print(f"=== {path.name}: {key['document']}")
        if a.report:
            report = Path(a.report).read_text(encoding="utf-8")
        else:
            doc = HERE / key["document"]
            if not doc.exists():
                print(f"  skipped: {doc.name} is not in the folder")
                continue
            report = run_checker(str(doc))
        total = [t + n for t, n in zip(total, score(key, report))]
    found, missed, false = total
    print(f"\nSCORE: found {found} of {found + missed} real problems, {false} known false finding(s)")


if __name__ == "__main__":
    main()
