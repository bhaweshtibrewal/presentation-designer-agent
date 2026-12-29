# The branded document kit: documents, spreadsheets, PDFs and HTML reports

Decks are one output. Teams also send proposals, reports, price sheets and one-page summaries. Build those from code on
the same kit, so a report looks like the deck it travels with. Then check the file that the reader will open.

## One kit, many formats

Keep a single tokens file (colours, fonts, sizes, spacing, logo files) and read it from every builder. A format never
gets its own copy of a colour or a font name.

| Format | Build it with | What the kit controls |
|---|---|---|
| Word document | a document library for your stack | heading styles, body font, table style, header and footer with the logo, page margins |
| Spreadsheet | a spreadsheet library | header row colour and font, number and date formats, column widths, frozen header, print area |
| PDF | export from the document or HTML builder | embedded fonts, page size, margins, page numbers |
| HTML report | a template plus a small stylesheet built from the tokens | type scale, colours, table style, print styles |

## Rules for every format

- Content lives in a data file (Markdown, JSON or CSV). The builder reads it. A rebuild picks up every change.
- Use the kit's styles by name. No direct formatting on single paragraphs or cells.
- Fonts: use the kit fonts and embed them in PDFs. If a reader's machine lacks a font, the export must not fall back
  silently. Check it.
- Text on the left, pictures on the right, the same as the slides.
- Tables: a header row in the kit style, numbers right-aligned, units in the header, not in every cell.
- A footer on every page with the document name, the date and the page number.

## Check the file the reader opens

| Format | Check |
|---|---|
| Word document | convert to PDF with the tool the reader uses, then read every page. Look for fallback fonts, broken tables and images that moved. |
| Spreadsheet | open it fresh. The header is frozen, formats are right (dates as dates, money with its currency), no cell shows an error value, formulas still point at the right ranges, the print area fits the page width. |
| PDF | fonts are embedded, links work, the page size is right, page numbers run in order. |
| HTML report | open it in a browser at desktop and phone widths, then print it to PDF and read that too. |

A failure is fixed in the builder or the data, then the whole file is rebuilt. Never patch the output by hand.

## Hand-back

- The built file and its PDF where one makes sense.
- The builder script and the data file.
- A short check report: format, checks run, result, anything that needed a fix.
