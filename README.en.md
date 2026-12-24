<p align="center"><img src="assets/taionis-logo.png" alt="Taionis" width="100"></p>
<h1 align="center">Taionis Word</h1>
<p align="center"><strong>Learn formatting from a Word example and apply it to an editable copy of your manuscript.</strong></p>
<p align="center"><a href="README.md">中文</a> · <b>English</b></p>

Taionis Word is an agent skill for academic documents. It reads paragraph styles and direct formatting from a filled DOCX or DOTX sample. You can export a reusable JSON profile from a single example, adjust it in a local browser editor, or apply it to another DOCX file. The result uses native Word paragraph styles.

![Original and formatted pages rendered by LibreOffice](docs/before-after.png)

## Install

Download the [ZIP](https://github.com/RongpengGong/Taionis-Word/archive/refs/heads/main.zip) and extract it, or clone this repository. Open a terminal in the project directory. Python 3.9 or later is required.

| Platform | Install for Codex | Include preview dependencies |
|---|---|---|
| macOS | `python3 install.py` | `python3 install.py --preview` |
| Windows | `py -3 install.py` | `py -3 install.py --preview` |

The installer checks for lxml and copies the skill without replacing an existing installation. For Claude Code or DeepSeek Harness, add `claude` or `dsh` after `install.py`. Page previews also require [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/). The core workflow and replay work without it.

## Try it

Start a new Codex chat, attach a sample, and ask

> Use $taionis-word to extract a reusable profile from this example. Include the local editor and flag inconsistent heading and body styles.

![Profile editor with representative paragraph IDs and match counts](docs/template-editor.png)

The most frequent complete format wins for each role. You can select a particular example paragraph instead. The editor and replay interface currently use Chinese labels. Export a JSON file to reuse your changes.

Attach a draft and either a reference document or an exported profile, then ask

> Use $taionis-word to format my draft from this profile. Keep the original margins, include data tables, skip the cover, and open the copy in Word.

![Local replay and formatting comparison](docs/review.png)

The live view runs in a separate browser window. The skill writes a new formatted.docx and checks it against the original. It does not enable Word Track Changes.

## Compatibility and privacy

- The sample was opened in Microsoft Word and WPS on macOS. Windows uses the same file engine. Launch arguments have been tested with mocks, pending verification on Windows hardware.
- The profile covers common fonts, paragraph settings, paper size and margins. The draft keeps its headers, footers, table borders, column widths and numbering. Check complex layouts, installed fonts and pagination in the target application.
- Paragraphs with fields, tracked revisions or content controls are skipped by default. Local scripts preserve embedded objects and verify document content after formatting.
- No additional API key is required. Profiles omit sample text. Plans, reports and previews can contain private text. Review them before sharing and check your agent's data settings.

For a reproducible demo, follow the [sample commands](README.md#本地试跑). Run `python3 tests/test_word.py` with lxml and python-docx installed to run the regression suite.

[Agent workflow](SKILL.md) · [Profile reference](references/format.md) · [Taionis image-AI](https://github.com/RongpengGong/Taionis-image-AI) · [Taionis image-PPT](https://github.com/RongpengGong/Taionis-image-PPT)
