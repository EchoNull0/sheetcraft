# Changelog

## 1.0.1

Documentation only: the README shown on npm now says 1.0 (it still said pre-release).

## 1.0.0

First release. Read and write .xlsx with no dependencies (Node 20+ and browsers).

- Cells, styles, rich text, merges, hyperlinks, comments, data validation, defined names
- Conditional formatting, tables, autoFilter, pictures, sheet protection
- Page setup, print areas and titles, views, tab color, document properties
- Row and column insert/delete that moves formulas, names, tables and more
- Lossless round trip of parts it does not model (charts, themes, ...)
- Streaming writer and reader, ZIP64
- exceljs-compatible layer: `sheetcraft/exceljs`

Known limits: no chart creation, threaded comments, in-cell pictures, new SHA-512 protection passwords, or encrypted files.
