import argparse
import json
import os
import sys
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
        order = report.get("page_order") or {}
        sequence = order.get("sequence") or []
        if order.get("checked"):
            for index in range(max(0, len(sequence) - 1)):
                if sequence[index] > sequence[index + 1]:
                    yield (f"Order differs from the deck. PDF p.{index + 1} matches slide "
                           f"{sequence[index]} and p.{index + 2} matches slide {sequence[index + 1]}.")
                    break
        else:
            for left, right in pairwise(report["pages"]):
                if left["slides"] and right["slides"] and left["slides"][0] > right["slides"][0]:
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
    parser.add_argument("--out", type=Path, metavar="NEW.json",
                        help="also write the JSON report to a new file (never overwrites)")
    args = parser.parse_args(argv)
    report = audit(args.deck, args.pdf)
    payload = json.dumps(report, indent=2) + "\n"
    if args.out is not None:
        fd = None
        info = None
        complete = False
        try:
            flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_NOFOLLOW", 0)
            fd = os.open(args.out, flags, 0o644)
            info = os.fstat(fd)
            with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
                fd = None
                handle.write(payload)
            complete = True
        except OSError:
            if fd is not None:
                os.close(fd)
            print("error: could not write --out file", file=sys.stderr)
            return 2
        finally:
            if not complete and info is not None:
                try:
                    if os.path.samestat(info, os.stat(args.out, follow_symlinks=False)):
                        args.out.unlink()
                except OSError:
                    pass
    if args.json:
        sys.stdout.write(payload)
    else:
        print("\n".join(render(report)))
    return {"clean": 0, "findings": 1, "uncertain": 2}[report["status"]]
