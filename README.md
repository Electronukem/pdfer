# PDFER: PDF to Word

Converts a PDF into a Word document that looks the same as the PDF, then checks that it does: it renders the `.docx` with Microsoft Word, compares the result with the PDF word by word, and corrects the file until the two match.

![The PDFER window converting a two-page report: the log shows each checking pass, ending with a fidelity score of 99.99](docs/screenshots/converting.gif)

*The app converting one of the sample PDFs (sped up about 4×).*

The output is built the way a person would build it in Word, so editing it behaves normally:

- **Paragraphs.** Each paragraph is one real paragraph, not one text box or line break per line, so typing reflows the text.
- **Alignment and indents.** Centering, right alignment and justification are real alignment settings. Indents are paragraph indents, not runs of spaces.
- **Columns of figures.** Text in columns (invoice lines, totals) uses tab stops: left, right and center.
- **Lists.** Bulleted and numbered lists are Word lists, so pressing Enter after the last item makes a new bullet or number.
- **Styles.** Body text uses Normal, and headings get Heading 1–3 or Title, set up to match the PDF.
- **Tables.** Tables are Word tables with real merged cells, borders and shading. A table that continues onto the next page is one table that breaks naturally.
- **Two-column layouts.** These become a two-column section with a column break where the PDF's left column ends.
- **Headers and footers.** These go in Word's header and footer, with a live page-number field.
- **Links.** Links stay clickable.
- **Images and shapes.** Images, rules and boxes stay where they were in the PDF.
- **File details.** The file looks like a normal Word document: current Word format (no compatibility mode), and your Office user name as author.

## Screenshots

Each pair shows the original PDF next to the converted `.docx` as Microsoft Word draws it. The images come from the samples in `tests/samples`.

**Newsletter:** rounded callout box, table, nested bullets, colored headings.

![Newsletter: original PDF and converted Word document side by side](docs/screenshots/newsletter.png)

**Invoice:** tab-stop columns, shaded header row, rules.

![Invoice: original PDF and converted Word document side by side](docs/screenshots/invoice.png)

**Two-column paper:** a real two-column section with a column break.

![Two-column paper: original PDF and converted Word document side by side](docs/screenshots/columns.png)

**Editing the result:** a sentence typed into the first paragraph reflows the text, pressing Enter after the last bullet adds a bullet, and the edited table cell (Denver, 48,200 to 49,100) keeps its alignment.

![Converted report before and after editing in Word](docs/screenshots/editing.png)

## Requirements

- Windows with **Microsoft Word** installed. Word is used to check each conversion; without it, files are still converted but not checked.
- Python 3.10 or newer.

## Setup

Run `setup.bat` once. It creates a private Python environment in `.venv` and installs the libraries listed in `requirements.txt`.

## Use

- **Window:** double-click **`PDF to Word.bat`**. Add PDFs, click **Convert**, then open the Word file or its comparison report.
- **Drag and drop:** drop one or more PDFs onto **`PDF to Word.bat`**. Each `name.docx` is written next to its PDF, with a `name_check` report folder.
- **Command line:**

  ```
  .venv\Scripts\python -m pdfer input.pdf                    # writes input.docx
  .venv\Scripts\python -m pdfer input.pdf -o out.docx --report
  .venv\Scripts\python -m pdfer folder_of_pdfs -o converted\   # a whole folder
  .venv\Scripts\python -m pdfer locked.pdf --password secret
  .venv\Scripts\python -m pdfer input.pdf --no-verify        # quick, unchecked
  ```

## Conversion engines

PDFER converts with [pdf2docx](https://github.com/ArtifexSoftware/pdf2docx) and then improves the result:

- **Scrambled text repair.** Some PDFs (often older Acrobat Distiller files) store text with private character codes and no character map, so every converter outputs gibberish. PDFER identifies each embedded glyph by matching its outline against the same font installed on your PC, and restores the real characters. Your PDF is never modified; a temporary corrected copy is used.
- **Page-edge text.** Text repeated at the very top or bottom of most pages (licence stamps, "For the exclusive use of…") goes into Word's header and footer instead of overflowing the page.
- **Hidden text.** Old Distiller files draw invisible runs of spaces inside body paragraphs. pdf2docx drops every text block that touches hidden text, which loses whole paragraphs; PDFER removes only the hidden runs themselves.
- **Merged columns.** pdf2docx sometimes writes a whole table column as one merged cell, with line breaks between entries, so the entries drift off their rows. Where the PDF shows each entry on its row's line, every row gets its own cell with its own text. Content that really spans rows, like a quote box, is left merged.
- **Cleanup.** pdf2docx's font names are mapped to installed fonts ("TimesNewRoman,Bold" becomes Times New Roman, bold; Palatino becomes Palatino Linotype). Text pdf2docx leaves without a font name, such as sideways table cells, gets the font the PDF draws it in. Runs with the same formatting are merged. Footnote marks become real superscripts. The body font becomes the Normal style.
- **Pages that overflow.** Each PDF page stays on one Word page. A sideways table is kept on its page by trimming empty spacer paragraphs around it (Word shortens a page when the footer reaches above the bottom margin), and a second copy of a table's ruling lines that pdf2docx sometimes adds is removed. Tuning pairs each Word page with the PDF page it shows, so one overflowing page doesn't hold up corrections on the pages after it.
- **Measured tuning.** Over up to 10 passes, measured against Word's rendering:
  - line spacing, paragraph spacing, table row heights, margins and header position are corrected;
  - each paragraph gets the alignment the PDF actually uses (justified or left);
  - lines are made to break at the same words as the PDF by condensing or expanding letter spacing slightly, at most 0.3pt. This is applied to the whole paragraph when one amount works, otherwise to the words of individual lines. There are no manual line breaks, so text still reflows when edited.

  The line-break model includes a measured Word behaviour: in Word 2013 and later, a justified line squeezes its spaces (by up to about a quarter) to fit one more word.

For documents of 10 pages or fewer, or when pdf2docx scores below 95, PDFER's own rebuild engine is tried as well, and the better-scoring file is kept. `--engine pdf2docx` or `--engine rebuild` forces one engine.

## How the check works

1. The PDF is read into characters with their fonts, sizes, colors and positions, plus drawn lines, boxes, tables and images.
2. Characters are grouped into lines, paragraphs, lists, tab-stop lines, tables and columns. Fonts are matched to installed fonts, and spacing is computed from the font metrics Word uses.
3. The `.docx` is written and opened in Word, which saves it as a PDF.
4. Every word in Word's PDF is matched to the same word in your PDF, and its position is measured.
5. The measured differences are turned into corrections: paragraph spacing, line spacing, indents, tab stops, the right edge where lines wrap, letter spacing, table row heights and page margins. Steps 3–5 repeat until the words line up, normally in 2–3 passes. The best version is kept.

The rules used for correction were measured in Word, not assumed. For example:
- Space between paragraphs is the larger of the space after one and the space before the next.
- Extra line spacing goes below the text.
- "Space before" is ignored at the top of a page.

The report (`*_check\report.html`) shows each page as the PDF, as Word draws the `.docx`, and as an overlay (red: only in the PDF; blue: only in Word). It also shows how many words sit within 1 point of their place in the PDF, and lists any font substitutions.

## Results on the included samples

`tests\run_samples.py` converts everything in `tests\samples` and writes the results to `examples\`:

| Sample | Made by | Words within 1 pt | Pixels | Text |
|---|---|---|---|---|
| report (headings, list, table, page break) | Word | 100% | 100% | 100% |
| long (header, footer, table across pages, image, link) | Word | 100% | 100% | 100% |
| invoice (tab columns, shading, rules) | drawn directly | 100% | 99.4% | 100% |
| newsletter (rounded box, nested bullets, kerned text) | Edge "Print to PDF" | 90% | 99% | 100% |
| columns (two-column body) | Word | 90% | 92% | 100% |
| scanned (no text layer) | image | page images kept | 100% | n/a |

`examples\report_edited.png` shows the converted report after editing it in Word: a sentence typed mid-paragraph reflows, pressing Enter after the last bullet adds a bullet, and an edited table cell keeps its alignment.

## Limits

- **Scanned PDFs** have no text to convert. Pages come through as images; run OCR first if you need editable text.
- **Fonts that aren't installed** are replaced by the closest installed font (Helvetica becomes Arial, Times becomes Times New Roman, Palatino becomes Palatino Linotype, Bookman becomes Bookman Old Style). The report lists each substitution. Letter spacing is adjusted so lines still break in the same places.
- **Old PDFs typeset with different font measurements** (such as 2005 Distiller files) still wrap differently on about 5% of lines, where a 0.3pt letter-spacing change isn't enough. PDFER won't insert manual line breaks, so paragraphs still reflow when you edit them.
- **pdf2docx table cells it joined itself** (e.g. a name and age written into one cell as "Levinson54") are kept as pdf2docx wrote them.
- **PDFs not made by Word** (browsers, design tools) can space words in justified lines and place lines slightly differently from Word. Line breaks are matched, but some words can sit 1–2 pt from their original spot.
- **Layouts with more than two columns**, overlapping text boxes, rotated text, form fields and right-to-left scripts are not rebuilt as editable Word structures. Rotated text and complex drawings become images in place.
- Checking needs Microsoft Word on Windows.

## Project layout

```
pdfer/fonts.py     installed-font lookup and Word's line metrics
pdfer/extract.py   PDF -> characters, rows, words, tables, shapes, figures
pdfer/layout.py    rows -> paragraphs, lists, tabs, styles, columns, margins
pdfer/writer.py    layout -> .docx (styles, numbering, tables, sections, shapes)
pdfer/render.py    .docx -> PDF through Word
pdfer/verify.py    word-by-word and pixel comparison, report images
pdfer/pipeline.py  the convert / check / correct loop and the HTML report
pdfer/gui.py       the window
tests/             sample generators and the regression script
```

## License

PDFER's own code is under the [MIT License](LICENSE). It depends on [PyMuPDF](https://github.com/pymupdf/PyMuPDF) and [pdf2docx](https://github.com/ArtifexSoftware/pdf2docx), which are licensed under the AGPL-3.0 (or a commercial license from Artifex); anyone distributing PDFER together with those libraries must also follow their terms.
