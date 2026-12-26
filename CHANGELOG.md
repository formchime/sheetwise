# Changelog

## 0.2.3 – 2026-12-26

- The bundle row in the Pro area and in More from FormChime now offers the Obsidian Pro Bundle as a clear alternative: six Pro licenses, including Sheetwise Pro, US$39 once. Buying Sheetwise Pro on its own stays US$9. The README Pro section says the same.

## 0.2.2 – 2026-12-23

- Settings adds the US$39 six-plugin bundle (Sheetwise, Binderwise, Importwise, Passagewise, Streakwise and Docxwise; US$39 once instead of US$76) as a plain row in the Pro area for free users and in More from FormChime. No popup.
- The short line under free Pro notices also mentions Passagewise (ebook highlights). Nothing is sent anywhere.

## 0.2.1 – 2026-12-22

- README screenshots for the import dialog, an imported table, and the Pro Base of row notes.
- Author name is FormChime in the plugin manifest and in the settings "More from" section.
- A Pro-only command no longer opens Settings on its own. Free users see a notice with See Sheetwise Pro and Don't show again, at most once per session. After a free import of one sheet from a workbook with more sheets, the completion notice can add one line that Pro imports every sheet at once, with the same buttons. A short line points to Importwise and Binderwise. Nothing is sent anywhere.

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
