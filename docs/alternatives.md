# Checking the copy that will be sent

Research date 2026-12-12. This review covers the documented workflows in the linked projects and product manuals. The search was limited to public documentation. It did not include hands-on testing of each product.

The acceptance case starts with one editable PPTX and one existing PDF. The deck contains three slides. Slide 2 is hidden. The two-page PDF contains slides 1 and 2, plus a speaker note from slide 1 on page 2. Counting pages gives the expected total. A reviewer needs to know that PDF page 2 matches hidden slide 2, that visible slide 3 has no match and that page 2 contains text from the notes on slide 1.

| Tool or feature | Documented workflow | Work still left for this case |
| --- | --- | --- |
| [Slide Handoff Check](https://github.com/jsksjosk199-lang/slide-handoff-check) | Inspect a PPTX for editability, speaker notes and hidden slides by slide number. | Check which of those items reached the actual PDF. A hidden slide in the source is allowed here. |
| [Safe to Send](https://github.com/hassanalshama/safe-to-send) and [amagi-docleak](https://github.com/amagilabs/amagi-docleak) | Scan PowerPoint files and PDFs for potential disclosure risks in each file. | Relate readable text in the PDF to a specific note in the deck, and account for the visible slides. |
| [pdf-pptx-compare](https://github.com/klippoth/pdf-pptx-compare) | Supply a PPTX and reference PDF, export the deck, compare rendered pages and create an annotated presentation. | Check slide visibility and the origin of notes in PDF text annotations without another render. |
| [SlideTransit](https://github.com/mikonyaa/slidetransit) | Compare a source PPTX and two PDF exports for rendering differences. Its documentation calls for a consistent hidden-slide policy and excludes notes and handouts. | Obtain a second export and separately investigate whether the first PDF contains private note text. |
| [Office File Editor & Viewer for VS Code](https://marketplace.visualstudio.com/items?itemName=ahati.office-file-editor-viewer) | Review the slide canvas, thumbnails and speaker notes in the editor. | Search the delivered PDF and reconcile slide and page numbers manually. |
| [PowerPoint Document Inspector](https://support.microsoft.com/en-us/office/collab-files/remove-hidden-data-and-personal-information-by-inspecting-documents-presentations-or-workbooks) | Inspect the presentation for hidden content and optionally remove notes from a copy. | Establish what an earlier PDF export already contains. |
| [LibreOffice PDF export settings](https://help.libreoffice.org/latest/en-GB/text/shared/guide/pdf_params.html?DbPAR=IMPRESS&System=UNIX) and [Adobe PDFMaker for Windows](https://helpx.adobe.com/my_ms/acrobat/using/creating-pdfs-pdfmaker-windows.html) | Configure the inclusion of hidden slides and notes. PDFMaker can store speaker notes as PDF text notes. | Check the received file when the export settings are unknown. Looking only at the page image can miss an annotation. |

Searches included GitHub repository descriptions and READMEs for `pptx pdf compare`, `powerpoint hidden slides notes` and `"exported pdf" "speaker notes" "hidden slides"`, plus the VS Code Marketplace, product manuals and searches for PPTX/PDF leakage and omitted slides. I found no documented one-step match for the acceptance case among these tools. A reviewer who needs visual fidelity, document cleanup or export controls should use the corresponding tool above.

## 调研结论

核对对象是实际准备发出去的两份文件。上表中的工具分别支持检查源稿、逐文件扫描、对比渲染结果、在编辑器里查看备注或设置导出选项。最接近的双文件工具会重新导出源稿并比较画面。查到的流程仍需人工把 PDF 页码、源稿可见性和备注来源对应起来。

本项目只做这一步。示例里两份 PDF 都有两页，问题版第 2 页却换成了源稿隐藏的第 2 张，同时夹带了源稿第 1 张的讲者备注。源稿第 3 张应出现但未匹配。若证据不足，应提示人工检查，不能只凭页数判断。调研范围限于以上公开资料。
