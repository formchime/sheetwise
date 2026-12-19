# Changelog

## 0.2.0 – 2026-12-19

- Open `.csv` and `.tsv` files as editable tables, and `.xlsx` / `.xlsm` workbooks as read-only tables, with a frozen header, live search and match count, duplicate-row highlighting, and column summaries (count, unique, and sum/average/min/max for numeric columns).
- CSV and TSV tables can be edited in place: change a cell, add a row or column, undo or redo, and save a sorted order. Copy the visible rows as a Markdown table or as spreadsheet cells.
- Markdown tables in notes: sort by a column, keep rows that match a search, align the source, summarize columns, and copy as Markdown or as spreadsheet cells.
- Pro: import every spreadsheet in a folder as Markdown tables. Free users can preview the folder and still import files one by one.

## 0.1.1 – 2026-12-17

- Directory review clean-up; no feature changes.
- The device code for the license activation label is kept in Obsidian's local storage, or in this plugin's `data.json` on Obsidian before 1.8.7; the plugin no longer touches `window.localStorage`.
- Internal: dropdown options in the import dialog no longer return a value from `forEach`.

## 0.1.0 – 2026-12-17

- First release: import .xlsx/.xlsm/.csv/.tsv as Markdown tables, convert pasted spreadsheet cells, export the table at the cursor to .xlsx or .csv.
- Pro: one note per row with typed properties and a Base, re-import that updates properties only, all sheets at once, export all tables in a note or a folder of notes to Excel.
