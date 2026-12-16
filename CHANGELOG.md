# Changelog

## 0.1.1 – 2026-12-17

- Directory review clean-up; no feature changes.
- The device code for the license activation label is kept in Obsidian's local storage, or in this plugin's `data.json` on Obsidian before 1.8.7; the plugin no longer touches `window.localStorage`.
- Internal: dropdown options in the import dialog no longer return a value from `forEach`.

## 0.1.0 – 2026-12-17

- First release: import .xlsx/.xlsm/.csv/.tsv as Markdown tables, convert pasted spreadsheet cells, export the table at the cursor to .xlsx or .csv.
- Pro: one note per row with typed properties and a Base, re-import that updates properties only, all sheets at once, export all tables in a note or a folder of notes to Excel.
