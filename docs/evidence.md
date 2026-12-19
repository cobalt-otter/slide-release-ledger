# Reading the evidence / 如何复核证据

## What a match means

1. The source order is the deck's presentation order. The [slide show flag](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.presentation.slide.show?view=openxml-3.0.1) distinguishes hidden slides. Missing flags default to visible. Text comes from local text frames, groups and table cells in shape-tree order. The [notes body](https://python-pptx.readthedocs.io/en/latest/api/slides.html#pptx.slide.NotesSlide.notes_text_frame) is read separately. A notes page with custom shapes, a broken reference or an ambiguous body requires review.
2. [pypdf](https://pypdf.readthedocs.io/en/stable/user/extract-text.html) extracts each PDF page. Text from each annotation's `/Contents` is an independent channel for matching notes. A comment cannot make a missing slide appear present.
3. All matching uses Unicode NFKC, case folding and only alphanumeric characters. The full normalized slide text must be at least 10 characters and occur contiguously on a page. Both directions must be unambiguous. Identical pages, multiple slides on a page, repeated matches across pages, short matches and missing text need review. The matching process allows a different page order.
4. A unique match for a hidden slide triggers `hidden_included`. An eligible visible slide with no matching page triggers `visible_missing` only when all PDF pages can be accounted for. An unresolved PDF page can explain a gap. When that happens, the tool withholds the omission finding and retains other evidence.
5. Each 16-character window from a note is checked against *all* slide bodies, including hidden ones. Windows found in a slide body are discarded. A remaining window found on any PDF page or in an annotation triggers `note_match`. A nonblank note with no such window yields `no_distinct_note_window`. If several notes contain a hit, the report lists possible sources. It reports the first hit for each new source separately for the page body and each annotation. Use these locations to inspect the original files.

## JSON, version 1

The `--json` option writes one object to standard output. All positions are one-based. The exit status `2` takes priority over `1` when evidence is incomplete. An unreadable input yields a report. Missing arguments instead produce a usage error on standard error.

| Field | How to read it |
| --- | --- |
| `status`, `schema_version` | Overall result and integer format version. |
| `slides[]` | Slide number, hidden flag, state, candidate PDF pages and normalized body fingerprint. |
| `pages[]` | PDF number, state, candidate slides and normalized page fingerprint. Candidates can be ambiguous. |
| `findings[]` | A reason, source slide and PDF page. A missing page is `null`. |
| `uncertainties[]` | Review reasons with page or slide numbers when available. |

For a note hit, `channel` is `body` or `annotation`. The latter carries the index in the page's `/Annots` array. `start` is a character position within the normalized page text or that individual annotation. A shared fragment has `slide: null` and a list in `source_slides`. The fingerprint `sha256_16` is the first 16 hexadecimal digits of SHA-256 over normalized UTF-8 text. It covers the 16-character fragment for a note finding, and the entire respective text for a page or slide. Page and slide hashes can differ when the PDF adds a footer.

## Limits

These are text matches. A matching phrase can occur by coincidence. Extraction order, partial text layers, substituted fonts and normalization can change results. A text layer can differ from what a reader sees. Content inside images, charts, SmartArt, masters, attachments, rich annotation data outside `/Contents` and metadata is outside this check. A mixed page can contain readable text and an undetectable image of notes. There is no check for unrecognized content added to an otherwise matching page. Review the final PDF visually as well. Use trusted files and a resource-limited environment for large documents.

## 中文说明

- 源稿按实际播放列表编号，隐藏页也计入。正文来自幻灯片本身的文本框、组合和表格。备注只读取备注正文占位符。备注页含额外形状、关系损坏或正文占位符不明确时，会提示人工复核。
- 双方文字先做 Unicode NFKC 规范化和大小写折叠，仅保留字母与数字，包括汉字。整张正文至少 10 个字符，须在 PDF 页内连续出现且双向唯一。PDF 没有可提取文字、重复或一页多张时，保留候选页，不据此判漏页。
- 备注按连续 16 个字符逐段检查。出现在任意幻灯片正文的片段会排除。剩余片段可在任意 PDF 页的正文或批注中命中。每页正文和每条批注各自记录每个来源的首次命中。批注不参与页码匹配。多张备注相同时列出全部候选来源。
- 页码、源稿编号、规范化文字起点和批注序号都从 1 开始。批注序号是 PDF 内部数组顺序，阅读器的显示顺序可能不同。`sha256_16` 是规范化文字 UTF-8 编码后 SHA-256 的前 16 个十六进制字符。页脚会改变整页指纹。
- 可复制出的文字和实际画面可能不同。图像中的备注、图表、母版、附件、元数据及批注中 `/Contents` 之外的内容不在检查范围内。页内有部分可读文字时，图片中的内容仍可能漏检。相同短语也可能碰巧出现。请结合原稿和准备交付的 PDF 人工确认。
