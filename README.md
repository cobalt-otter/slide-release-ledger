# Slide Release Ledger

Check one PPTX against **the PDF you are about to send**. A two-page PDF can have the expected page count and still contain the wrong second slide. This offline command maps pages to slides and looks for speaker-note text in the PDF body and annotations.

[中文快速开始](#中文快速开始) · [How matching works](docs/evidence.md) · [Alternatives reviewed](docs/alternatives.md) · [MITNC-1.0](LICENSE)

## Quick start

Use a source checkout and Python 3.10 or later. The commands below use a POSIX shell. The first install needs packages from PyPI or a local wheelhouse. All checks run locally without Office, a converter, an API key or network access.

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install '.[test]'
python examples/make_demo.py
slide-release-ledger demo/deck.pptx demo/clean.pdf
slide-release-ledger demo/deck.pptx demo/issues.pdf
```

Both synthetic PDFs have two pages. The first command returns `0`. The second deliberately returns `1` and identifies three things to review.

```text
FINDINGS   3 slides, 2 PDF pages, 3 findings
[note_match] PDF p.2 annotation #1, normalized character 1, 16 chars #4f34cc21bbffc6d9 (possible note sources: 1)
[hidden_included] PDF p.2 includes hidden slide 2
[visible_missing] No PDF page matched visible slide 3
```

Open page 2 and its comments, then check slides 1–3 in the deck. If you correct the export, rerun the check on the replacement PDF. For your own files, use a one-slide-per-page export. The source deck can keep its hidden slides and private notes.

```sh
slide-release-ledger "final deck.pptx" handout.pdf
python -m slide_release_ledger "final deck.pptx" handout.pdf --json > review.json
```

The checker only reads the inputs. The report gives page numbers, character counts and short fingerprints. It avoids printing slide and note text. Keep the report private too. Fingerprints can be compared against guessed text.

## 中文快速开始

在源码目录中用 Python 3.10 或更高版本运行。以下命令适用于 POSIX 终端。首次安装需要能获取依赖，之后可以断网使用。无需安装 Office 或重新导出。示例生成器会在指定目录内写入三个同名样例文件，请使用空目录。

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install '.[test]'
python examples/make_demo.py demo
slide-release-ledger demo/deck.pptx demo/clean.pdf
slide-release-ledger demo/deck.pptx demo/issues.pdf --json
```

两份合成 PDF 都有两页。第一份返回 `0`。第二份故意返回 `1`，请核对以下三处。

| 证据 | 去哪里看 |
| --- | --- |
| `note_match` | PDF 第 2 页第 1 条批注里，有一段文字与源稿第 1 张的讲者备注匹配。 |
| `hidden_included` | PDF 第 2 页的正文与源稿隐藏的第 2 张匹配。 |
| `visible_missing` | 源稿第 3 张可见，但在 PDF 里没有匹配页。 |

换成自己的文件时，执行 `slide-release-ledger "最终稿.pptx" "待发讲义.pdf"`。默认每张可见幻灯片应对应一个 PDF 页。工具只读输入文件，按页给出证据，不回显备注原文。修正导出后，再对实际要发的文件运行一次。

## Results / 结果

| Exit | Status | Meaning / 含义 |
| --- | --- | --- |
| 0 | `clean` | No issue found in the supported text checks. 可检查的文字范围内未发现问题。 |
| 1 | `findings` | Inspect the listed slides and pages. 请复核列出的页码与证据。 |
| 2 | `uncertain` | Evidence is incomplete. Other findings remain in the report. 证据不足，仍会列出能确认的线索。参数用法错误也返回 2。 |

**Before printing, check page order and layout in the final PDF.** A reordered PDF can still return `CLEAN`. When that happens, the text report points to the first pair of consecutive pages whose slide numbers go backwards. Skipping a hidden slide is fine. The reminder does not change the exit code or the JSON report.

**打印前请核对最终 PDF 的页序和版面。** 即使页序改变，文字检查也可能返回 `CLEAN`。此时终端会指出第一处幻灯片编号倒退的相邻页。例如第 1 页对应第 3 张、第 2 页对应第 1 张。跳过隐藏页属于正常情况。页序提示不改变退出码或 JSON 报告。

**Scope.** The check expects one full slide per page and searchable text. Duplicate or image-only pages, short text, ambiguous matches, unreadable inputs and unsupported notes need review. No OCR, visual comparison or automatic redaction is performed. A clean result cannot establish that a file is safe to distribute.

**适用范围。** 只核对每页一张幻灯片、文字可提取的 PDF。正文至少需要 10 个规范化字符，备注需要至少 16 个仅在备注中出现的连续字符。重复、无文字、文字太短、解析失败或无法唯一匹配时，请人工复核。工具不做 OCR 或版面对比，也不删除信息。`clean` 无法保证文件可以安全外发。[判定细节与局限](docs/evidence.md)

## Tests / 测试

After the quick start, run `python -m pytest -q`. For a runtime-only install, use `python -m pip install .`. The demo and tests use the optional `test` dependencies.

完成快速开始后，运行 `python -m pytest -q`。只想核对已有文件可用 `python -m pip install .`。生成样例和测试需要安装 `test` 依赖。具体实测环境见[验证记录](docs/verification.md)。

本分支中本项目有权授权的原创材料使用 [MITNC-1.0](LICENSE)。已发布的旧版、第三方组件和单独标注许可的快照，均保留各自的原许可。


## 0.2.0 additions

JSON reports now include `page_order` (`checked`, `monotonic`, `sequence` of matched slide numbers in PDF page order, bounded `inversions` pairs of 1-based PDF page indices, and `inversions_truncated`) without changing `status` or exit codes. Reordered clean pages still exit `0`; inspect `page_order.monotonic` if page order matters downstream. Pass `--out NEW.json` to also save the JSON report exclusively (never overwriting an existing file); write failures exit `2` with empty stdout.
