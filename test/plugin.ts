import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser as XDOMParser } from '@xmldom/xmldom';
import { App, MarkdownView, TFile, TFolder, createFragment, notices, parseFm } from './obsidian-mock';
import SheetwisePlugin, { clipboardRows, readWorkbook } from '../src/main';
import { readXlsx } from '../src/sheet';

function fail(m: string): never { console.error('FAIL ' + m); process.exit(1); }
function assert(c: unknown, m: string): asserts c { if (!c) fail(m); }

// The plugin uses the global DOMParser (browser). xmldom stands in for it here.
(globalThis as unknown as { DOMParser: unknown }).DOMParser = class { parseFromString(s: string, t: string) { return new XDOMParser().parseFromString(s, t as 'text/html'); } };
(globalThis as unknown as { window: unknown }).window = { setTimeout, open: () => {} };
(globalThis as unknown as { activeDocument: unknown }).activeDocument = {};
(globalThis as unknown as { createFragment: unknown }).createFragment = createFragment;
const xml = { parse: (s: string) => new XDOMParser().parseFromString(s, 'application/xml') as unknown as Document };

class FakeEditor {
	constructor(public text: string, public line = 0, public ch = 0) {}
	getValue() { return this.text; }
	getCursor() { return { line: this.line, ch: this.ch }; }
	getLine(n: number) { return this.text.split('\n')[n] ?? ''; }
	replaceSelection(s: string) { const lines = this.text.split('\n'); const l = lines[this.line] ?? ''; lines[this.line] = l.slice(0, this.ch) + s + l.slice(this.ch); this.text = lines.join('\n'); }
	replaceRange(s: string, from: { line: number; ch: number }, to: { line: number; ch: number }) {
		const lines = this.text.split('\n');
		const start = lines.slice(0, from.line).concat([(lines[from.line] ?? '').slice(0, from.ch)]);
		const endTail = (lines[to.line] ?? '').slice(to.ch);
		const inserted = s.split('\n');
		inserted[inserted.length - 1] = inserted[inserted.length - 1] + endTail;
		this.text = start.slice(0, -1).concat([start[start.length - 1] + inserted[0]], inserted.slice(1), lines.slice(to.line + 1)).join('\n');
	}
}

void (async () => {
	const app = new App();
	const plugin = new SheetwisePlugin(app as never, { id: 'sheetwise' } as never);
	await plugin.onload();
	const ids = plugin.commands.map((c) => c.id).join(',');
	assert(ids === 'import-spreadsheet,paste-as-table,export-table,export-all-tables,export-folder,sort-table,filter-table,summarize-table,align-table,copy-table-markdown,copy-table-tsv,batch-import-folder,open-pro-settings', 'commands ' + ids);
	assert(plugin.commands.every((c) => !c.id.includes('sheetwise')), 'command ids must not contain the plugin id');
	assert(plugin.extensions.csv === 'sheetwise-csv' && plugin.extensions.tsv === 'sheetwise-csv' && plugin.extensions.xlsx === 'sheetwise-xlsx' && plugin.extensions.xlsm === 'sheetwise-xlsx', 'table views ' + JSON.stringify(plugin.extensions));
	assert(!plugin.isPro(), 'free by default');

	const bytes = new Uint8Array(readFileSync(join(__dirname, '..', 'test', 'fixtures', 'lo', 'openpyxl.xlsx')));
	const wb = readWorkbook('Reading list.xlsx', bytes, xml, true);

	// Free: one sheet as a new note. Multi-sheet workbook adds the Pro line once.
	let openedSettings = 0;
	plugin.openProSettings = () => { openedSettings++; };
	const f = await plugin.runImport('Reading list.xlsx', wb, { sheet: 0, mode: 'note', headerRow: true, titleColumn: 0, keyColumn: -1, folder: '' }, null);
	assert(f instanceof TFile && f.path === 'Spreadsheets/Reading list – Books.md', 'note path ' + (f as TFile)?.path);
	const md = f.data as string;
	assert(md.includes('| Dune | Frank Herbert | 412 | 2024-03-05 | 90% | TRUE | [site](https://example.org/dune) |'), 'table row: ' + md);
	const firstNotice = notices[notices.length - 1];
	assert(firstNotice.includes('Imported “Reading list.xlsx” as 1 note.'), 'import notice ' + firstNotice);
	assert(firstNotice.includes('This workbook has ' + wb.sheets.length + ' sheets; Sheetwise Pro imports all of them at once.'), 'multi-sheet offer ' + firstNotice);
	assert(firstNotice.includes('See Sheetwise Pro') && firstNotice.includes("Don't show again"), 'offer buttons ' + firstNotice);
	assert(firstNotice.includes('Importwise') && firstNotice.includes('Binderwise'), 'cross-plugin line ' + firstNotice);
	assert(openedSettings === 0, 'import notice does not open settings');
	assert(plugin.proPromptShown, 'offer marked shown this session');
	// Second import never overwrites.
	const f2 = await plugin.runImport('Reading list.xlsx', wb, { sheet: 0, mode: 'note', headerRow: true, titleColumn: 0, keyColumn: -1, folder: '' }, null);
	assert((f2 as TFile).path === 'Spreadsheets/Reading list – Books 1.md' && (f as TFile).data === md, 'no overwrite');
	assert(!notices[notices.length - 1].includes('Sheetwise Pro imports all of them'), 'offer once per session: ' + notices[notices.length - 1]);

	// Free: at the cursor.
	const ed = new FakeEditor('Intro text', 0, 10);
	await plugin.runImport('Reading list.xlsx', wb, { sheet: 1, mode: 'cursor', headerRow: true, titleColumn: 0, keyColumn: -1, folder: '' }, ed as never);
	assert(ed.text.startsWith('Intro text\n\n| Column 1 | Q1 | Q2 |'), 'cursor insert: ' + ed.text);

	// Pro modes refuse without Pro, and write nothing.
	const before = app.vault.files.size;
	const r0 = await plugin.runImport('Reading list.xlsx', wb, { sheet: 0, mode: 'rows', headerRow: true, titleColumn: 0, keyColumn: -1, folder: 'Books' }, null);
	assert(r0 === null && app.vault.files.size === before && notices[notices.length - 1].includes('Sheetwise Pro'), 'rows refused');
	const r1 = await plugin.runImport('Reading list.xlsx', wb, { sheet: 'all', mode: 'note', headerRow: true, titleColumn: 0, keyColumn: -1, folder: '' }, null);
	assert(r1 === null && app.vault.files.size === before, 'all sheets refused');
	assert(await plugin.exportAllTables(f as TFile) === null, 'export all refused');
	assert(openedSettings === 0, 'export all does not open settings');
	assert(await plugin.exportFolder((f as TFile).parent as TFolder) === null, 'export folder refused');
	assert(openedSettings === 0, 'export folder does not open settings');

	// Pro (stubbed): one note per row + base, then re-import updates properties only.
	plugin.isPro = () => true;
	const rr = await plugin.runImport('Reading list.xlsx', wb, { sheet: 0, mode: 'rows', headerRow: true, titleColumn: 0, keyColumn: -1, folder: 'Books' }, null) as { created: number; updated: number; base: string };
	assert(rr.created === 4 && rr.base === 'Books/Reading list.base', 'rows result ' + JSON.stringify(rr));
	const dune = app.vault.getAbstractFileByPath('Books/Dune.md') as TFile;
	assert(dune, 'Dune note');
	const p = parseFm(dune.data as string).fm;
	assert(p['Pages'] === 412 && p['Done'] === true && p['Read on'] === '2024-03-05' && p['Link'] === '[site](https://example.org/dune)', 'props ' + JSON.stringify(p));
	assert(app.vault.getAbstractFileByPath('Books/Line1 Line2.md'), 'multiline name');
	const base = (app.vault.getAbstractFileByPath('Books/Reading list.base') as TFile).data as string;
	assert(base.includes('file.inFolder("Books")') && base.includes('- Pages'), 'base ' + base);
	dune.data = (dune.data as string) + '\nMy own review.\n';
	const wb2 = readXlsx(bytes, xml);
	wb2.sheets[0].rows[1][2] = { kind: 'number', num: 500, text: '500' };
	const again = await plugin.runImport('Reading list.xlsx', wb2, { sheet: 0, mode: 'rows', headerRow: true, titleColumn: 0, keyColumn: -1, folder: 'Books' }, null) as { created: number; updated: number; unchanged: number };
	assert(again.created === 0 && again.updated === 1 && again.unchanged === 3, 're-import ' + JSON.stringify(again));
	assert(parseFm(dune.data as string).fm['Pages'] === 500 && (dune.data as string).includes('My own review.'), 'updated, body kept: ' + dune.data);

	// Key column match: the user renamed a note; it is still found by its Author value, not duplicated.
	const ab = app.vault.getAbstractFileByPath('Books/A B.md') as TFile;
	assert(ab, 'A B note');
	app.vault.files.delete(ab.path);
	const renamed = await app.vault.create('Books/My renamed note.md', ab.data as string);
	const keyed = await plugin.runImport('Reading list.xlsx', wb2, { sheet: 0, mode: 'rows', headerRow: true, titleColumn: 0, keyColumn: 1, folder: 'Books' }, null) as { created: number; updated: number; unchanged: number };
	assert(keyed.created === 0 && keyed.unchanged === 4 && !app.vault.getAbstractFileByPath('Books/A B.md') && renamed.data === ab.data, 'keyed ' + JSON.stringify(keyed));

	// Export: table at cursor (free path) and all tables (Pro) produce real workbooks.
	const host = await app.vault.create('Spreadsheets/Two tables.md', '| a | b |\n|---|---|\n| 1 | x |\n\ntext\n\n| k | v |\n| - | - |\n| y | 2024-01-01 |\n');
	const ed2 = new FakeEditor(host.data as string, 6, 0);
	plugin.settings.exportFormat = 'xlsx';
	const x1 = await plugin.exportTableAtCursor(ed2 as never, host);
	assert(x1 && x1.path === 'Spreadsheets/Two tables table.xlsx', 'export path ' + x1?.path);
	const back = readXlsx(new Uint8Array(x1.data as ArrayBuffer), xml);
	assert(back.sheets[0].rows[1][0].text === 'y' && back.sheets[0].rows[1][1].kind === 'date', 'export content');
	const x2 = await plugin.exportAllTables(host);
	assert(x2 && readXlsx(new Uint8Array(x2.data as ArrayBuffer), xml).sheets.length === 2, 'two sheets');
	plugin.settings.exportFormat = 'csv';
	const x3 = await plugin.exportTableAtCursor(new FakeEditor(host.data as string, 0, 0) as never, host);
	assert(x3 && x3.path.endsWith('.csv') && (x3.data as string) === 'a,b\r\n1,x\r\n', 'csv ' + JSON.stringify(x3?.data));

	// Folder export (Pro).
	const books = app.vault.getAbstractFileByPath('Books') as TFolder;
	const x4 = await plugin.exportFolder(books);
	assert(x4 && x4.path === 'Books/Books.xlsx', 'folder export ' + x4?.path);
	const fr = readXlsx(new Uint8Array(x4.data as ArrayBuffer), xml).sheets[0].rows;
	assert(fr[0][0].text === 'Note' && fr.some((r) => r[0].text === 'Dune'), 'folder rows');
	const outDir = join(__dirname, 'exports'); mkdirSync(outDir, { recursive: true });
	writeFileSync(join(outDir, 'folder.xlsx'), new Uint8Array(x4.data as ArrayBuffer));
	writeFileSync(join(outDir, 'tables.xlsx'), new Uint8Array(x2.data as ArrayBuffer));

	// Paste conversion.
	plugin.isPro = () => false;
	const ed3 = new FakeEditor('', 0, 0);
	let prevented = false;
	const evt = { defaultPrevented: false, preventDefault: () => { prevented = true; }, clipboardData: { getData: (t: string) => (t === 'text/html' ? '<table><tr><td></td><td>B</td></tr><tr><td>1</td><td><a href="https://x.org">x</a></td></tr></table>' : '\tB\n1\tx') } };
	plugin.onPaste(evt as never, ed3 as never);
	assert(prevented && ed3.text.startsWith('| Column 1 | B |') && ed3.text.includes('[x](https://x.org)'), 'paste: ' + ed3.text);
	const ed4 = new FakeEditor('', 0, 0); let p2 = false;
	plugin.onPaste({ defaultPrevented: false, preventDefault: () => { p2 = true; }, clipboardData: { getData: (t: string) => (t === 'text/plain' ? 'just words' : '') } } as never, ed4 as never);
	assert(!p2 && ed4.text === '', 'plain text untouched');
	assert(clipboardRows('', 'a\tb\nc\td')?.length === 2, 'tsv rows');
	void MarkdownView;

	{
		// 0.1.1: Obsidian without app.loadLocalStorage -> device code kept in data.json, stable across reloads.
		const saved = plugin as unknown as { data: Record<string, unknown> | null };
		const dc = (saved.data ?? {}).deviceCode;
		assert(typeof dc === 'string' && /^[0-9a-z]{4}$/.test(dc), 'device code in data.json ' + JSON.stringify(dc));
		assert(plugin.deviceCode === dc, 'plugin uses stored device code');
		const againDev = new SheetwisePlugin(app as never, { id: 'sheetwise' } as never);
		(againDev as unknown as { data: unknown }).data = saved.data; // same data.json
		await againDev.onload();
		assert(againDev.deviceCode === dc, 'device code stable after reload');
		const local = new Map<string, unknown>();
		const app2 = new App() as unknown as { loadLocalStorage: (k: string) => unknown; saveLocalStorage: (k: string, v: string) => void; data?: unknown };
		app2.loadLocalStorage = (k) => local.get(k) ?? null; app2.saveLocalStorage = (k, v) => { local.set(k, v); };
		const pluginDev2 = new SheetwisePlugin(app2 as never, { id: 'sheetwise' } as never);
		await pluginDev2.onload();
		assert(local.get('sheetwise-device-code') === pluginDev2.deviceCode, 'device code in app local storage');
		assert(!((app2 as { data?: Record<string, unknown> }).data ?? {}).deviceCode, 'data.json untouched when app local storage exists');

		// License unlock path: a granted key for this benefit unlocks Pro; a key for another benefit does not.
		{
			const { LicenseManager, DEFAULT_LICENSE_CONFIG } = await import('../src/license/licenseManager');
			const { EMPTY_LICENSE } = await import('../src/license/types');
			const ok = { id: 'a1', status: 'granted', organization_id: DEFAULT_LICENSE_CONFIG.organizationId, benefit_id: DEFAULT_LICENSE_CONFIG.benefitId, customer_id: 'c', usage: 1, limit_activations: 5, expires_at: null };
			let state = { ...EMPTY_LICENSE };
			const lm = new LicenseManager({ ...EMPTY_LICENSE }, DEFAULT_LICENSE_CONFIG, async () => ({ status: 200, json: ok }), () => 1e12, async (c) => { state = c; });
			lm.setDeviceLabel(plugin.deviceLabel);
			await lm.activate('KEY-OK', plugin.deviceLabel);
			assert(lm.isPro() && state.status === 'valid', 'granted key unlocks Pro: ' + JSON.stringify(state));
			const lm2 = new LicenseManager({ ...EMPTY_LICENSE }, DEFAULT_LICENSE_CONFIG, async () => ({ status: 200, json: { ...ok, benefit_id: 'f52b112a-940e-4eee-9c3a-8035a6120780' } }), () => 1e12, async () => {});
			await lm2.activate('KEY-OTHER', plugin.deviceLabel);
			assert(!lm2.isPro(), 'other product key stays locked');
		}

		// Free table-at-cursor tools: sort, filter, align, summary, clipboard text.
		{
			const note = '| Name | Pages |\n| --- | ---: |\n| Dune | 412 |\n| A B | 10 |\n| Dune | 412 |\n';
			const ed = new FakeEditor(note, 3, 0);
			assert(plugin.applySort(ed as never, 1, 'asc') && ed.text.includes('| A B | 10 |') && ed.text.indexOf('| A B | 10 |') < ed.text.indexOf('| Dune | 412 |'), 'sort pages: ' + ed.text);
			const edf = new FakeEditor(note, 2, 0);
			assert(plugin.applyFilter(edf as never, 'a b') && edf.text.includes('| A B | 10 |') && !edf.text.includes('| Dune |'), 'filter: ' + edf.text);
			const eds = new FakeEditor(note, 2, 0);
			const sum = plugin.tableSummary(eds as never);
			assert(sum && sum.rowCount === 3 && sum.stats[1].numeric && sum.stats[1].sum === 834 && sum.stats[1].min === 10 && sum.stats[1].max === 412, 'summary ' + JSON.stringify(sum));
			const eda = new FakeEditor('| a | b |\n| --- | --- |\n| long | x |\n', 2, 0);
			assert(plugin.alignTableAtCursor(eda as never) && eda.text.includes('| long | x   |'), 'align: ' + JSON.stringify(eda.text));
			const tsv = plugin.tableClipboard(new FakeEditor(note, 2, 0) as never, 'tsv');
			assert(tsv === 'Name\tPages\nDune\t412\nA B\t10\nDune\t412', 'tsv ' + JSON.stringify(tsv));
			const md = plugin.tableClipboard(new FakeEditor(note, 2, 0) as never, 'markdown');
			assert(md && md.includes('| Name | Pages |') && md.includes('| Dune | 412 |'), 'markdown clipboard');
		}

		// Batch folder import: free preview writes nothing; Pro writes one note per file and never overwrites.
		{
			await app.vault.createFolder('Inbox');
			await app.vault.create('Inbox/one.csv', 'Title,N\nAlpha,1\n');
			await app.vault.create('Inbox/two.csv', 'Title,N\nBeta,2\n');
			const inbox = app.vault.getAbstractFileByPath('Inbox') as TFolder;
			plugin.isPro = () => false;
			const before = app.vault.files.size;
			const preview = await plugin.previewBatch(inbox);
			assert(preview.files.length === 2 && preview.previewMarkdown.includes('| Title | N |') && preview.previewMarkdown.includes('Alpha'), 'batch preview ' + preview.previewMarkdown);
			assert(await plugin.runBatchImport(inbox) === 0 && app.vault.files.size === before, 'batch refused without Pro');
			assert(openedSettings === 0, 'batch import does not open settings');
			assert(notices[notices.length - 1].includes('Sheetwise Pro'), 'batch refusal notice');
			plugin.isPro = () => true;
			assert(await plugin.runBatchImport(inbox) === 2, 'batch wrote two notes');
			const alpha = app.vault.getFiles().find((f) => f.basename === 'one' && f.extension === 'md');
			assert(alpha && (alpha.data as string).includes('| Alpha | 1 |'), 'batch note ' + alpha?.path);
			const again = await plugin.runBatchImport(inbox);
			assert(again === 2 && app.vault.getFiles().some((f) => f.path.endsWith('one 1.md')), 'batch never overwrites');
			plugin.isPro = () => false;
		}

		// Don't show again persists; a new session still hides the Pro notice.
		{
			plugin.proPromptShown = false;
			plugin.settings.proPromptDismissed = true;
			await plugin.saveSettings();
			const n = notices.length;
			assert(await plugin.exportAllTables(f as TFile) === null, 'dismissed still refuses export');
			assert(openedSettings === 0, 'dismissed export does not open settings');
			assert(notices.length === n + 1 && !notices[notices.length - 1].includes('See Sheetwise Pro'), 'dismissed hides buttons: ' + notices[notices.length - 1]);
			const reloaded = new SheetwisePlugin(app as never, { id: 'sheetwise' } as never);
			(reloaded as unknown as { data: unknown }).data = (plugin as unknown as { data: unknown }).data;
			await reloaded.onload();
			assert(reloaded.settings.proPromptDismissed === true, 'dismissed flag persisted');
		}
	}
	console.log('plugin smoke test passed');
})().catch((e) => fail(String(e instanceof Error ? e.stack : e)));
