# Verification / 验证记录

Tested 2026-12-12 on macOS 27.2.1 (26B131), Apple silicon arm64, CPython 3.10.22. Runtime libraries were python-pptx 1.0.2 and pypdf 6.21.4. Fixture and test tools were ReportLab 4.5.1 and pytest 9.2.0.

Run the [quick start](../README.md#quick-start), then run `python -m pytest -q`. The tests generate their own decks and PDFs. The demo generator writes `deck.pptx`, `clean.pdf` and `issues.pdf` to the selected directory. Use an empty directory for the demo.

| Exercise | Expected outcome |
| --- | --- |
| Source contains a hidden slide and private notes, PDF contains only visible slides | Exit 0 |
| Same page count, hidden slide replaces a visible slide, note in annotation | Exit 1, three findings |
| Note-only phrase in running text, including Chinese | Source and PDF page reported |
| Note text reused in slide bodies | No disclosure finding from shared wording |
| Repeated slide text, different page footers, image-only PDF, missing inputs, encrypted PDF or broken notes relationships | Exit 2 with review reasons |
| Other reliable evidence alongside an unresolved page | Exit 2 and the independent findings remain available |

The fixtures are synthetic. One additional clean PDF was produced with Apple Quartz and Core Text to exercise a second PDF writer. No live Office or LibreOffice conversion was tested. The checks do not certify compatibility with every exporter or OS.

实测系统为 macOS 27.2.1（arm64），Python 3.10.22。测试使用合成文件，另用 Apple Quartz 和 Core Text 独立生成了一份正常 PDF。未验证真实 Office、LibreOffice 导出链路或其他操作系统。复现方式见[中文快速开始](../README.md#中文快速开始)。

## Release check for 0.1.0

- 31 repository tests passed in a fresh environment installed from the source directory with the test extra.
- 28 separate command-line scenarios passed against the built wheel in a second environment with runtime dependencies only. These include repeated slides with differing footers, a note in the second annotation of a different page, Chinese text with a full-width digit, presentation order differing from part names and a notes page with a custom text box.
- The acceptance checks compared input hashes before and after each run, parsed the JSON and checked the process status. Some scenarios overlap the repository tests.
- The installations used uv 0.13.12 and cached packages with networking disabled. The source tests are included here. The independent release checks were run separately.
