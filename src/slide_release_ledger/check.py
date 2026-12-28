"""Compare extracted text without exposing source strings in the report."""

import hashlib
from itertools import pairwise
import logging
import posixpath
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pypdf import PdfReader

STANDARD_NOTE_FIELDS = {
    PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.SLIDE_IMAGE, PP_PLACEHOLDER.SLIDE_NUMBER,
    PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.HEADER, PP_PLACEHOLDER.FOOTER,
}
MIN_BODY = 10
NOTE_WINDOW = 16


def normalize(raw: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKC", raw).casefold() if c.isalnum())


def evidence(text: str) -> dict:
    return {"chars": len(text), "sha256_16": hashlib.sha256(text.encode()).hexdigest()[:16]}


@dataclass
class Slide:
    body: str
    hidden: bool | None
    notes: str = ""  # Raw until validation, so punctuation-only notes aren't ignored.


@dataclass
class Page:
    body: str
    annotations: tuple[tuple[int, str], ...] = ()


def shape_text(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from shape_text(shape.shapes)
        elif shape.has_table:
            for cell in shape.table.iter_cells():
                yield cell.text
        elif shape.has_text_frame:
            yield shape.text


def notes_consistent(path, loaded):
    """python-pptx silently ignores some missing targets. Check both directions."""
    with ZipFile(path) as archive:
        parts = Counter()
        forward, reverse = {}, {}
        for name in archive.namelist():
            if name.startswith("ppt/notesSlides/") and name.endswith(".xml"):
                parts[name] += 1
            if not name.startswith(("ppt/slides/_rels/", "ppt/notesSlides/_rels/")):
                continue
            if not name.endswith(".rels"):
                continue
            source = name.replace("/_rels/", "/").removesuffix(".rels")
            is_slide = source.startswith("ppt/slides/")
            links = forward if is_slide else reverse
            for rel in ElementTree.fromstring(archive.read(name)):
                if not rel.get("Type", "").endswith("/notesSlide" if is_slide else "/slide"):
                    continue
                if source in links or rel.get("TargetMode") == "External":
                    return False
                target = posixpath.join(posixpath.dirname(source), rel.attrib["Target"])
                links[source] = posixpath.normpath(target).lstrip("/")
        return (loaded == len(forward) == len(reverse) and
                parts == Counter(forward.values()) == Counter(reverse.keys()) and
                all(reverse[note] == slide for slide, note in forward.items()))


def read_slides(path, problems):
    deck = Presentation(str(path))
    slides = []
    loaded_notes = 0
    flags = {"0": True, "false": True, "1": False, "true": False}
    for number, slide in enumerate(deck.slides, 1):
        hidden = flags.get(slide._element.get("show", "1"))
        if hidden is None:
            problems.append(dict(kind="invalid_show", slide=number))
        try:
            body = normalize("".join(shape_text(slide.shapes)))
        except Exception:
            body = ""
            problems.append(dict(kind="slide_text_error", slide=number))
        notes = ""
        try:
            if slide.has_notes_slide:
                loaded_notes += 1
                if any(not shape.is_placeholder or shape.placeholder_format.type not in STANDARD_NOTE_FIELDS
                       for shape in slide.notes_slide.shapes):
                    problems.append(dict(kind="unsupported_note_shape", slide=number))
                frame = slide.notes_slide.notes_text_frame
                if frame is None or len(slide.notes_slide._element.xpath('.//p:ph[@type="body"]')) != 1:
                    problems.append(dict(kind="ambiguous_note_body", slide=number))
                else:
                    notes = frame.text
        except Exception:
            problems.append(dict(kind="notes_error", slide=number))
        slides.append(Slide(body, hidden, notes))
    try:
        consistent = notes_consistent(path, loaded_notes)
    except Exception:
        consistent = False
    if not consistent:
        problems.append(dict(kind="notes_relationship_error"))
    if not slides:
        problems.append(dict(kind="empty_deck"))
    return slides


def read_pages(path, problems):
    pages = []
    with path.open("rb") as stream:
        reader = PdfReader(stream, strict=True)
        if reader.is_encrypted:
            problems.append(dict(kind="encrypted_pdf"))
            return pages
        for number in range(1, len(reader.pages) + 1):
            try:
                page = reader.pages[number - 1]
            except Exception:
                problems.append(dict(kind="pdf_page_error", page=number))
                pages.append(Page(""))
                continue
            try:
                raw = page.extract_text()
                if "\ufffd" in raw or "\x00" in raw:
                    problems.append(dict(kind="pdf_encoding", page=number))
                    raw = ""
            except Exception:
                problems.append(dict(kind="pdf_text_error", page=number))
                raw = ""
            annotations = []
            try:
                refs = tuple(page.annotations or ())
            except Exception:
                problems.append(dict(kind="annotation_error", page=number))
                refs = ()
            for index, ref in enumerate(refs, 1):
                try:
                    value = ref.get_object().get("/Contents")
                    if value is not None:
                        value = value.get_object()
                        if isinstance(value, str) and "\ufffd" not in value and "\x00" not in value:
                            annotations.append((index, normalize(value)))
                        else:
                            problems.append(dict(kind="annotation_encoding", page=number))
                except Exception:
                    problems.append(dict(kind="annotation_error", page=number))
            pages.append(Page(normalize(raw), tuple(annotations)))
    if not pages:
        problems.append(dict(kind="empty_pdf"))
    return pages


def windows(text):
    for start in range(len(text) - NOTE_WINDOW + 1):
        yield text[start:start + NOTE_WINDOW]


def check_notes(slides, pages, findings, problems):
    body_windows = {part for slide in slides for part in windows(slide.body)}
    sources = defaultdict(list)
    for number, slide in enumerate(slides, 1):
        if not slide.notes.strip():
            continue
        unique = set(windows(normalize(slide.notes))) - body_windows
        if not unique:
            problems.append(dict(kind="no_distinct_note_window", slide=number))
        for part in unique:
            sources[part].append(number)
    for number, page in enumerate(pages, 1):
        for channel, texts in [("body", [(None, page.body)]), ("annotation", page.annotations)]:
            for index, text in texts:
                reported = set()
                for offset, part in enumerate(windows(text), 1):
                    matches = sources.get(part)
                    if matches and not reported.issuperset(matches):
                        # Multiple slides can contain the same note fragment.
                        findings.append(dict(
                            kind="note_match", page=number, channel=channel,
                            slide=matches[0] if len(matches) == 1 else None,
                            source_slides=matches, start=offset, annotation=index,
                            **evidence(part),
                        ))
                        reported.update(matches)


def compare(slides, pages, report):
    problems = report["uncertainties"]
    findings = report["findings"]
    check_notes(slides, pages, findings, problems)
    slide_counts = Counter(s.body for s in slides)
    page_counts = Counter(p.body for p in pages)
    candidates = defaultdict(list)
    resolved = {}
    unknown_page = not pages or any(p["kind"] == "pdf_warning" for p in problems)
    for number, page in enumerate(pages, 1):
        hits = [i for i, s in enumerate(slides, 1) if s.body and s.body in page.body]
        for i in hits:
            candidates[i].append(number)
        if not page.body:
            reason = "no_pdf_text"
        elif page_counts[page.body] > 1:
            reason = "duplicate_pdf_text"
        elif not hits:
            reason = "no_body_match"
        elif len(hits) > 1:
            reason = "multiple_slide_matches"
        elif len(slides[hits[0] - 1].body) < MIN_BODY:
            reason = "short_body_match"
        else:
            reason = None
        if reason:
            problems.append(dict(kind=reason, page=number))
            unknown_page = True
        else:
            resolved[number] = hits[0]
        report["pages"].append(dict(page=number, state="uncertain", slides=hits,
                                    **evidence(page.body)))

    # Different page numbers or footers can mask a repeated PDF body.
    unknown_page = unknown_page or any(len(hits) > 1 for hits in candidates.values())
    for number, slide in enumerate(slides, 1):
        hits = candidates[number]
        state = "uncertain"
        if len(slide.body) < MIN_BODY:
            problems.append(dict(kind="short_slide_text", slide=number))
        elif slide_counts[slide.body] > 1:
            problems.append(dict(kind="duplicate_slide_text", slide=number))
        elif len(hits) > 1:
            problems.append(dict(kind="multiple_page_matches", slide=number))
        elif slide.hidden is not None:
            if hits and resolved.get(hits[0]) == number:
                state = "hidden_included" if slide.hidden else "matched"
                report["pages"][hits[0] - 1]["state"] = state
                if slide.hidden:
                    findings.append(dict(kind=state, slide=number, page=hits[0]))
            elif not hits and not unknown_page:
                state = "hidden_excluded" if slide.hidden else "visible_missing"
                if not slide.hidden:
                    findings.append(dict(kind=state, slide=number, page=None))
        report["slides"].append(dict(slide=number, hidden=slide.hidden, state=state,
                                     pages=hits, **evidence(slide.body)))

    sequence = [resolved[p] for p in sorted(resolved)]
    checked = bool(pages) and len(resolved) == len(pages) and not problems
    inversions = []
    truncated = False
    if checked:
        for i in range(len(sequence)):
            for j in range(i + 1, len(sequence)):
                if sequence[i] > sequence[j]:
                    if len(inversions) >= 100:
                        truncated = True
                        break
                    inversions.append([i + 1, j + 1])
            if truncated:
                break
        report["page_order"] = {
            "checked": True,
            "monotonic": all(a < b for a, b in pairwise(sequence)),
            "sequence": sequence,
            "inversions": inversions,
            "inversions_truncated": truncated,
        }


class PDFWarnings(logging.Handler):
    """Record warnings without echoing PDF content or paths to stderr."""

    def emit(self, record):
        self.warned = True


def audit(deck: Path, pdf: Path) -> dict:
    report = dict(schema_version=1, slides=[], pages=[], findings=[], uncertainties=[],
                  page_order={"checked": False, "monotonic": None, "sequence": [],
                              "inversions": [], "inversions_truncated": False})
    problems = report["uncertainties"]
    try:
        slides = read_slides(deck, problems)
    except Exception:
        problems.append(dict(kind="deck_read_error"))
        slides = []
    logger = logging.getLogger("pypdf")
    handler = PDFWarnings(logging.WARNING)
    handler.warned = False
    old_handlers, old_propagate = logger.handlers, logger.propagate
    logger.handlers, logger.propagate = [handler], False
    try:
        pages = read_pages(pdf, problems)
    except Exception:
        problems.append(dict(kind="pdf_read_error"))
        pages = []
    finally:
        logger.handlers, logger.propagate = old_handlers, old_propagate
    if handler.warned:
        problems.append(dict(kind="pdf_warning"))
    compare(slides, pages, report)
    report["status"] = "uncertain" if problems else "findings" if report["findings"] else "clean"
    return report
