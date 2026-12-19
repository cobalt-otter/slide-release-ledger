import argparse
import json
from itertools import pairwise
from pathlib import Path

from .check import audit

PRINT_CHECK = ("CLEAN covers text checks only. "
               "Before printing, check page order and layout in the final PDF.")


def numbers(values):
    return ", ".join(map(str, values)) or "none"


def render(report):
    yield (f"{report['status'].upper()}   {len(report['slides'])} slides, "
           f"{len(report['pages'])} PDF pages, {len(report['findings'])} findings")
    if report["status"] == "clean":
        yield PRINT_CHECK
        for left, right in pairwise(report["pages"]):
            if left["slides"][0] > right["slides"][0]:
                yield (f"Order differs from the deck. PDF p.{left['page']} matches slide "
                       f"{left['slides'][0]} and p.{right['page']} matches slide "
                       f"{right['slides'][0]}.")
                break
    for item in report["findings"]:
        kind, slide, page = item["kind"], item["slide"], item["page"]
        if kind == "hidden_included":
            yield f"[{kind}] PDF p.{page} includes hidden slide {slide}"
        elif kind == "visible_missing":
            yield f"[{kind}] No PDF page matched visible slide {slide}"
        else:
            where = f"annotation #{item['annotation']}" if item["annotation"] else "body"
            yield (f"[{kind}] PDF p.{page} {where}, normalized character {item['start']}, "
                   f"{item['chars']} chars #{item['sha256_16']} "
                   f"(possible note sources: {numbers(item['source_slides'])})")
    for issue in report["uncertainties"]:
        where = " ".join(f"{key} {value}" for key, value in issue.items() if key != "kind")
        yield f"[uncertain] {issue['kind']} {where}".rstrip()
    if report["pages"]:
        yield "\nPDF page -> candidate slides   (normalized page text)"
    for page in report["pages"]:
        yield (f"  p.{page['page']} -> {numbers(page['slides'])}  {page['state']}  "
               f"{page['chars']} chars #{page['sha256_16']}")
    unmatched = [s for s in report["slides"] if s["state"] not in ("matched", "hidden_included")]
    if unmatched:
        yield "\nUnpaired or unresolved slides"
    for source in unmatched:
        yield (f"  slide {source['slide']}  {source['state']}  "
               f"{source['chars']} chars #{source['sha256_16']}")


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Audit a single-slide-per-page PDF against its PPTX.",
        epilog=PRINT_CHECK,
    )
    parser.add_argument("deck", type=Path, metavar="DECK.pptx")
    parser.add_argument("pdf", type=Path, metavar="EXPORT.pdf")
    parser.add_argument("--json", action="store_true", help="print a versioned JSON report")
    args = parser.parse_args(argv)
    report = audit(args.deck, args.pdf)
    print(json.dumps(report, indent=2) if args.json else "\n".join(render(report)))
    return {"clean": 0, "findings": 1, "uncertain": 2}[report["status"]]
