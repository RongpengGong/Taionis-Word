# Format profile v1

A reference supplies examples, not blank placeholders. If a necessary role never appears, report it or map the sample explicitly. Do not copy example prose into the target. For a proposal or publisher layout that must retain fixed sections, start from an already populated copy of that template and keep its page settings.

## Roles

`title`, `subtitle`, `h1` through `h9`, `abstract_heading`, `abstract`, `keywords`, `body`, `figure` (standalone image paragraph only), `figure_caption`, `table_caption`, `caption`, `table_header`, `table_body`, `references_heading`, `reference`, `list`, `skip`. A generic caption may supply either caption type. Heading 1 can supply the two special section headings. Body can supply an absent abstract or keywords format. Numbered lists are normally kept. Use `--chars 0` on inspect to omit previews. Roles files use string IDs and role names. Picks files use role names and numeric IDs. An override cannot unlock fields, content controls, tracked revisions or empty paragraphs.

## Profile editing

UTF-8 JSON with schema `taionis-word/1`. Each entry in roles contains p (paragraph properties) and r (font properties). Use actual booleans for b, i, smallCaps, caps, keepNext, keepLines, pageBreakBefore, widowControl, snapToGrid, contextualSpacing and adjustRightInd. Store numeric Word values as decimal strings.

| Key | Meaning |
|---|---|
| r.ascii / hAnsi / eastAsia | Western / high ANSI / East Asian font name |
| r.sz / color / tracking | Half-points (24 = 12 pt), RGB hex without # or auto, character spacing in twentieths of a point |
| p.jc | left, center, right, both (justify) or distribute |
| p.lineRule / line | auto uses 240 per line (360 = 1.5 lines), exact and atLeast use twentieths of a point |
| p.before / after / firstLine / hanging / left / right | Twentieths of a point. Choose either firstLine or hanging |
| p.firstLineChars / hangingChars | Hundredths of a character. 200 = two characters. Remove competing absolute indents |
| p.outlineLvl | 0 = heading 1, 1 = heading 2, 9 = body |
| sections[].pgSz / pgMar | Paper width, height, orientation and margins in twentieths of a point, about 567 per cm |

For example, to change 12 pt body text to 10.5 pt use `roles.body.r.sz = "21"`. To reuse the profile without changing section settings, use `--pages keep`. Auto matches section counts and preserves conflicting orientations in multi-section files. Repeat broadcasts one reference section across the draft by explicit request. Table mode only styles cell paragraphs. Borders, column widths and repeating headers remain as supplied.

A local profile uses the most frequent full format per role, breaking ties by document order. `matches`, `samples` and `example` allow review. Paragraph formatting includes inherited styles. Font estimates use the dominant character-weighted value for each property. Theme font names are resolved when the theme provides a mapping. Missing fonts, inherited table formatting, complex scripts, Word compatibility options, document grids and floating objects may affect rendering. Verify critical examples visually. Keep snippets, previews and original filenames private.

## Installing a portable copy

After extracting the ZIP, run `python3 install.py` on macOS or `py -3 install.py` on Windows in this directory. The platform wrappers `./install.sh` and `install.cmd` call the same installer. Default target is Codex. Use `install.py claude` or `install.py dsh` for another agent. Optional `--preview` installs the two Python render helpers. LibreOffice is a separate optional application. The installer will not replace an existing skill folder. Start a new chat after installation. Python 3.9+ with lxml suffices for extraction, formatting, verification and the local replay.
