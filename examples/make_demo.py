"""Generate a synthetic PPTX and two independently authored single-slide PDFs."""

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches
from reportlab.pdfgen.canvas import Canvas

SLIDES = [
    ("Workshop agenda and introductions", False, "Discuss the private pilot budget in person"),
    ("Internal pricing assumptions", True, ""),
    ("Next steps for participants", False, ""),
]


def make_demo(directory: Path) -> None:
    directory.mkdir(parents=True, exist_ok=True)
    deck = Presentation()
    for text, hidden, notes in SLIDES:
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1)).text = text
        if hidden:
            slide._element.set("show", "0")
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
    deck.save(directory / "deck.pptx")

    for name, indices in [("clean", [0, 2]), ("issues", [0, 1])]:
        pdf = Canvas(str(directory / f"{name}.pdf"), pagesize=(720, 540), invariant=1)
        for index in indices:
            pdf.drawString(72, 380, SLIDES[index][0])
            if index == 1:
                pdf.textAnnotation(SLIDES[0][2], Rect=(50, 50, 80, 80))
            pdf.showPage()
        pdf.save()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", nargs="?", type=Path, default=Path("demo"))
    make_demo(parser.parse_args().directory)
