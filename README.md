# Sheetwise

Open Excel and CSV files in Obsidian as real tables, import them as Markdown tables, or as one note per row with properties and a ready-made Base. Paste cells from a spreadsheet as a clean table, and export tables back to Excel. Built for desktop and mobile. Everything runs on your device: no Excel needed, no account and no upload.

![Sheetwise before and after](https://formchime.com/assets/obsidian-gifs/sheetwise-before-after.gif)
*Before → after: spreadsheet rows locked inside .xlsx become a clean Markdown table in Obsidian with dates, percentages, TRUE/FALSE, and links kept.*

![Import dialog for Reading list.xlsx, with a sheet picker, import mode, and a Markdown preview before anything is written](docs/import-dialog.png)

![The Books sheet imported as a Markdown table in an Obsidian note, with dates, percentages, TRUE/FALSE and a link](docs/imported-table.png)

**Pro feature:** one note per row, shown in a Base with typed properties.

![Pro feature: imported rows as notes, shown in a Base with Author, Pages, Read on, Rating, Done and Link](docs/row-notes-base.png)

**Optional payments.** Opening a spreadsheet as a table, importing a sheet as a Markdown table, converting pasted spreadsheet cells, searching and summarizing tables, and exporting the table at the cursor are free, with no time limit. An optional one-time Pro upgrade adds one note per row with typed properties and a Base, re-import that updates properties without touching your writing, every sheet of a workbook at once, Excel export of all tables in a note or of a whole folder of notes, and importing every spreadsheet in a folder as Markdown tables. See [Pro](#pro) below.

## Install

In Obsidian, open **Settings → Community plugins → Browse**, search for **Sheetwise**, then choose **Install** and **Enable**.

To install by hand, download `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/formchime/sheetwise/releases/latest), put them in `.obsidian/plugins/sheetwise/` inside your vault, then enable Sheetwise under **Settings → Community plugins**.

## How to use it

**Open a spreadsheet as a table**

Click a `.csv` or `.tsv` file to edit it as a table, or an `.xlsx` / `.xlsm` workbook to browse it. The header stays put while you scroll. Search filters rows and shows the match count. Duplicate rows are highlighted. The footer shows how many cells are filled in each column, and sum, average, min and max when the column is numeric. Click a column name to sort. In a CSV or TSV you can edit cells, add a row or column, undo, and save the sorted order. **Copy as Markdown table** and **Copy as spreadsheet cells** copy the rows that match the search. Turn off **Open .csv and .tsv files as tables** in settings if you want those files as plain text.

**Work with a Markdown table in a note**

Put the cursor in a table and run **Sort the table at the cursor**, **Filter rows in the table at the cursor**, **Summarize columns in the table at the cursor**, **Align the table at the cursor**, **Copy the table at the cursor as a Markdown table**, or **Copy the table at the cursor as spreadsheet cells**.

**Import a file**

1. Run **Sheetwise: Import a spreadsheet (.xlsx, .csv)** from the command palette, or click the ribbon icon. You can also right-click an `.xlsx` or `.csv` file in the file explorer and choose **Import with Sheetwise**.
2. Pick a file in your vault, or **Choose a file on this device…**.
3. Choose the sheet and how to import it: a table at the cursor, a table in a new note, or one note per row (Pro). The dialog shows the size and a preview of the Markdown.
4. Press **Import**. Nothing in your vault is overwritten; a taken note name gets a number.

**Paste cells**

Copy cells in Excel, Google Sheets, Numbers or LibreOffice and paste into a note. Two or more columns become a Markdown table. Single cells and normal text paste as usual. To paste a single column as a table, run **Sheetwise: Paste spreadsheet cells as a table**.

**Export**

Put the cursor in a table and run **Sheetwise: Export the table at the cursor to a spreadsheet**. The .xlsx (or .csv, see settings) is saved next to the note. In Excel the header row is bold and frozen, with a filter; numbers, dates, TRUE/FALSE and links keep their type.

## What is handled

| In the spreadsheet | In the note | Free | Pro |
| --- | --- | :-: | :-: |
| One sheet of an .xlsx/.xlsm, or a .csv/.tsv file | Markdown table | ✓ | ✓ |
| Blank header cells, repeated header names | `Column 1`, `Name 2` so the table always renders | ✓ | ✓ |
| `|` characters and line breaks inside cells | `\|` and `<br>` | ✓ | ✓ |
| Hyperlinks | `[text](url)` | ✓ | ✓ |
| Dates and times, percentages | ISO dates (`2024-03-05`, `2024-01-02T13:30`), `90%` | ✓ | ✓ |
| Formulas | The value Excel last calculated | ✓ | ✓ |
| Merged cells | Value repeated in every covered cell (can be turned off) | ✓ | ✓ |
| Cells pasted from a spreadsheet app | Markdown table, links kept | ✓ | ✓ |
| The table at the cursor | .xlsx or .csv | ✓ | ✓ |
| Each row | One note, other columns as typed properties (number, date, checkbox, text) | | ✓ |
| The imported rows | A `.base` file that shows them as a table, columns in spreadsheet order | | ✓ |
| A changed spreadsheet, imported again | Properties updated, your writing below them untouched; match by note name or an ID column | | ✓ |
| Every sheet of a workbook | One note (or one folder of row notes) per sheet | | ✓ |
| All tables in a note | One workbook, one sheet per table | | ✓ |
| A folder of notes | One row per note, one column per property | | ✓ |
| A `.csv` / `.tsv` file in the vault | Editable table with search, sort and column summaries | ✓ | ✓ |
| An `.xlsx` / `.xlsm` workbook in the vault | Read-only table, one tab per sheet | ✓ | ✓ |
| A Markdown table in a note | Sort, filter, align, column summary, copy | ✓ | ✓ |
| Every spreadsheet in a folder | One Markdown table note per file (preview is free) | | ✓ |

Not supported: old binary .xls files and .numbers/.ods files (save them as .xlsx or .csv first), charts, pictures, cell colours and fonts, and formulas that were never calculated (some generated files have no saved results; open and save them in Excel first).

## Pro

Sheetwise Pro is a one-time purchase of US$9 (plus tax where it applies), with no subscription. Details and the buy button are on the [Sheetwise page](https://formchime.com/sheetwise/#pro). It adds the Pro rows in the table above. The free features will stay free.

When you choose one note per row or all sheets in the import dialog, or you ask to import every spreadsheet in a folder, Sheetwise says that this is a Pro feature and offers **See Sheetwise Pro**. A Pro-only command shows a notice with **See Sheetwise Pro** and **Don't show again**; Settings open only if you press **See Sheetwise Pro**. After a free import of one sheet from a workbook that has more sheets, the completion notice can add one line that Pro imports every sheet at once. Folder import still shows a preview of the files and of the first table, and writes nothing until Pro is active.

Pro will not be sold in Japan. After you buy, Polar emails you a license key; paste it into the plugin's settings and press **Activate**. One key works on up to 5 devices.

Or choose the [Obsidian Pro Bundle](https://formchime.com/obsidian-bundle/) (6 plugins, US$39 once), which includes Sheetwise Pro.

## Network use

- Opening tables, importing, pasting and exporting never use the network. Files are read and written on your device and never uploaded. A file picked from your device is read once and is not copied into your vault.
- Pro license (only after you enter a key and press **Activate**): the key, the FormChime Polar organization ID, an activation ID and a device label such as `Obsidian – macOS – a1b2` are sent to Polar (`api.polar.sh`) to activate and validate the key, then at most once a day. **Remove** sends the key and activation ID to Polar to free the device slot. A key is accepted only if Polar reports the Sheetwise Pro license benefit (`benefit_id` check), so keys for other FormChime products do not unlock Pro. Pro keeps working offline for 7 days after the last successful check.
- Opening the settings tab without an active key calls `https://formchime.com/api/region` to decide whether to show Buy Pro (it is not sold in Japan). The server sees only your IP address and stores nothing.
- No telemetry, analytics or ads. Spreadsheet contents, note contents, file names and vault names are never sent anywhere.

## Accounts

No account is needed to use the plugin. Buying Pro happens on Polar's checkout page (Polar is the merchant of record), which asks for an email address for the receipt and license key.

## More from FormChime

The settings tab has a **More from FormChime** section with plain links to our other plugins (Importwise, Docxwise, Binderwise, Passagewise and Streakwise) and the Obsidian Pro Bundle (6 plugins, US$39 once), which includes Sheetwise Pro. It is static text inside the plugin's own settings: nothing is loaded from the internet and nothing is tracked.

## Privacy

- License key: kept in Obsidian's Keychain (Obsidian 1.11.4 or later), otherwise in this plugin's `data.json`.
- Settings: kept in this plugin's `data.json` in your vault's `.obsidian` folder.
- Imported notes and exported workbooks are ordinary files in your vault.

## Known limits

- Tested with automated tests (workbooks saved by LibreOffice and openpyxl, plus hand-built files) and in Obsidian on Linux desktop. Not yet checked on a phone, on macOS or on Windows, or with files saved by Microsoft Excel itself.
- Up to 250,000 filled cells per file.

## Support

Email support@formchime.com.

## Development

```sh
npm install
npm run build   # type check + bundle main.js
npm run lint
npm test        # XLSX/CSV reading and writing, tables, search and summaries, row notes, license rules, plugin smoke test
```

## License

MIT. Copyright (c) 2026 Smallbench Labs. See [LICENSE](LICENSE).

Microsoft Excel is a trademark of Microsoft Corporation. Sheetwise is not affiliated with or endorsed by Microsoft.

## Other FormChime plugins

Step by step, with screenshots: [How to import an Excel spreadsheet into Obsidian](https://formchime.com/excel-to-obsidian/).

Other plugins from FormChime, each with a free version:

- [Importwise](https://formchime.com/importwise/): imports Word `.docx` files (including Google Docs downloads) as clean Markdown notes. [Guide](https://formchime.com/import-word-to-obsidian/)
- [Docxwise](https://formchime.com/docxwise/): exports an Obsidian note, a folder or linked notes to a clean `.docx` file. [Guide](https://formchime.com/obsidian-to-word/)
- [Passagewise](https://formchime.com/passagewise/): imports Kindle, Kobo, KOReader and Moon+ Reader highlights into one note per book. [Guide](https://formchime.com/kobo-highlights-to-obsidian/)
- [Streakwise](https://formchime.com/streakwise/): turns the habits in your daily notes into a heatmap and streak tracker. [Guide](https://formchime.com/obsidian-writing-streak/)
- [Binderwise](https://formchime.com/binderwise/): imports a Scrivener 3 or 2 zip backup as folders and notes in binder order. [Guide](https://formchime.com/scrivener-to-obsidian/)
- [Mapwise](https://formchime.com/mapwise/): shows a note as a mind map built from its headings and lists. [Guide](https://formchime.com/obsidian-mind-map/)

Or choose the [Obsidian Pro Bundle](https://formchime.com/obsidian-bundle/) (6 plugins, US$39 once), which includes Sheetwise Pro. Bought separately, the six Pro licenses are US$76.

See how all seven plugins fit together in order (01–07): [FormChime Obsidian Workflow](https://formchime.com/obsidian-workflow/).
