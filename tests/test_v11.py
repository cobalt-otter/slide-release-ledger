"""Tests for machine-readable page_order evidence and exclusive --out output."""
import json
import os
from pathlib import Path
import subprocess
import sys

from test_check import deck_at, pdf_at, A, B, C, make_demo

from slide_release_ledger.check import audit
from slide_release_ledger.cli import main, render  


def test_page_order_fields_for_ordered_and_reordered_clean_exports(tmp_path):
    ordered = pdf_at(tmp_path, A, C)
    deck = deck_at(tmp_path, A, C)
    report = audit(deck, ordered)
    assert report["status"] == "clean"
    order = report["page_order"]
    assert order["checked"] is True and order["monotonic"] is True
    assert order["sequence"] == [1, 2] and order["inversions"] == []

    reversed_pdf = pdf_at(tmp_path, C, A)
    rev = audit(deck, reversed_pdf)
    assert rev["status"] == "clean"  # exit-code contract unchanged
    assert rev["page_order"]["checked"] is True and rev["page_order"]["monotonic"] is False
    assert rev["page_order"]["sequence"] == [2, 1]
    assert rev["page_order"]["inversions"] == [[1, 2]]
    assert "Order differs" in "\n".join(render(rev))


def test_page_order_unknown_when_pages_unresolved(tmp_path):
    deck = deck_at(tmp_path, A, B)
    pdf = pdf_at(tmp_path, A, A)
    report = audit(deck, pdf)
    assert report["page_order"]["checked"] is False
    assert report["page_order"]["monotonic"] is None


def test_out_writes_json_exclusively_and_preserves_stdout_and_exit(tmp_path, capsys):
    make_demo(tmp_path)
    deck = tmp_path / "deck.pptx"
    clean_pdf = tmp_path / "clean.pdf"
    out = tmp_path / "saved.json"
    assert main([str(deck), str(clean_pdf), "--json", "--out", str(out)]) == 0
    first_stdout = capsys.readouterr().out
    assert json.loads(first_stdout) == json.loads(out.read_text(encoding="utf-8"))

    sentinel = out.read_bytes()
    assert main([str(deck), str(clean_pdf), "--out", str(out)]) == 2
    captured = capsys.readouterr()
    assert captured.out == ""
    assert out.read_bytes() == sentinel

    # Non-JSON stdout remains human-readable when --out is used.
    text_out = tmp_path / "text.json"
    assert main([str(deck), str(clean_pdf), "--out", str(text_out)]) == 0
    text_stdout = capsys.readouterr().out
    assert text_stdout.startswith("CLEAN")
    assert json.loads(text_out.read_text(encoding="utf-8"))["status"] == "clean"


def test_cli_subprocess_supports_out(tmp_path):
    make_demo(tmp_path)
    target = tmp_path / "sub.json"
    run = subprocess.run(
        [sys.executable, "-m", "slide_release_ledger", str(tmp_path / "deck.pptx"),
         str(tmp_path / "clean.pdf"), "--json", "--out", str(target)],
        capture_output=True, text=True, timeout=60,
        env={**os.environ, "PYTHONPATH": str(Path(__file__).resolve().parents[1] / "src")},
    )
    assert run.returncode == 0 and not run.stderr
    assert json.loads(run.stdout) == json.loads(target.read_text(encoding="utf-8"))
