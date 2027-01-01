import {
	App, ButtonComponent, Editor, FuzzyMatch, FuzzySuggestModal, MarkdownView, Menu, Modal, Notice, Platform, Plugin, PluginSettingTab, Setting,
	SettingDefinitionGroup, SettingDefinitionItem, TAbstractFile, TFile, TFolder, normalizePath, requestUrl, requireApiVersion, WorkspaceLeaf,
} from 'obsidian';
import { Cell, readCsv, readHtmlTable, readXlsx, trimBlank, Workbook } from './sheet';
import { SheetOpenError } from './zip';
import { XmlParser } from './xml';
import { findTables, frontmatter, MdTable, notesToRows, planRowNotes, PropValue, RowPlan, toMarkdownTable, uniqueHeaders } from './markdown';
import { alignMarkdownTable, columnStats, ColumnStat, filterTable, sortTable, SortDir, tableAtLine, tableToTsv } from './tableOps';
import { BatchImportModal, BatchPreview, FilterTableModal, SortTableModal, SummaryModal } from './tableUi';
import { CSV_VIEW, CsvTableView, TableViewHost, XLSX_VIEW, XlsxTableView } from './tableView';
import { OutSheet, writeCsv, writeXlsx } from './xlsxWrite';
import { LicenseManager, DEFAULT_LICENSE_CONFIG } from './license/licenseManager';
import { EMPTY_LICENSE, HttpPost, LicenseCache } from './license/types';
import { makePolarPost } from './license/polarHttp';
import { KeyStore, selectKeyStore } from './license/keyStore';
import { BuyGate } from './license/buyGate';
import { CHECKOUT_READY, CHECKOUT_URL } from './license/checkout';
import { ConsentState, openCheckoutIfConsented, PRICE_LABEL } from './license/consent';
import { buildConsentBlock } from './license/consentUi';
import { obsidianHttpGetJson } from './license/obsidianHttp';
import { appLocalStore, buildDeviceLabel, dataJsonDeviceStore, getDeviceCode } from './license/deviceLabel';
import { multiSheetOfferText, renderProPrompt, shouldShowProPrompt } from './proNotice';
import {
	OBSIDIAN_BUNDLE_URL, appendBundleButton, renderComparisonTable, renderLicenseFeedback,
	renderMilestoneNotice, shouldShowMilestoneOffer,
} from './upgradeUi';

interface Settings {
	folder: string;
	headerRow: boolean;
	fillMerged: boolean;
	alignNumbers: boolean;
	convertPaste: boolean;
	exportFormat: 'xlsx' | 'csv';
	openAfter: boolean;
	openTables: boolean;
	license: LicenseCache;
	/** Device code, only written on Obsidian versions without app.loadLocalStorage (before 1.8.7). */
	deviceCode?: string;
	/** The Pro notice was turned off with "Don't show again". */
	proPromptDismissed: boolean;
	freeUseCount: number;
	milestoneOfferDismissed: boolean;
}

const DEFAULTS: Settings = {
	folder: 'Spreadsheets',
	headerRow: true,
	fillMerged: true,
	alignNumbers: true,
	convertPaste: true,
	exportFormat: 'xlsx',
	openAfter: true,
	openTables: true,
	license: { ...EMPTY_LICENSE },
	proPromptDismissed: false,
	freeUseCount: 0,
	milestoneOfferDismissed: false,
};

/** Other FormChime plugins, shown as plain links in settings (static, no network). */
const MORE_PLUGINS = [
	{ id: 'importwise', name: 'Importwise', desc: 'Import Word .docx files as clean Markdown notes.' },
	{ id: 'docxwise', name: 'Docxwise', desc: 'Export notes to clean .docx files without Pandoc.' },
	{ id: 'binderwise', name: 'Binderwise', desc: 'Import Scrivener projects as folders and notes in binder order.' },
	{ id: 'passagewise', name: 'Passagewise', desc: 'Import ebook highlights into one note per book, without duplicates.' },
	{ id: 'streakwise', name: 'Streakwise', desc: 'A habit heatmap and streak tracker for your daily notes.' },
];

/** US$39 six-plugin bundle page. Static link to formchime.com, opened in a new window like the Terms link; nothing is fetched. */
export const BUNDLE_URL = 'https://formchime.com/obsidian-bundle/';
export const BUNDLE_ROW_NAME = 'Obsidian Pro Bundle: 6 plugins, US$39';
export const BUNDLE_ROW_DESC = 'Or choose the Obsidian Pro Bundle (6 plugins, US$39 once), which includes Sheetwise Pro. One purchase unlocks Pro in all six FormChime plugins: Sheetwise, Binderwise, Importwise, Passagewise, Streakwise and Docxwise. US$39 once instead of US$76 bought separately. Polar sends one license key per plugin.';
function bundleRow(visible?: () => boolean): Row {
	return { name: BUNDLE_ROW_NAME, desc: BUNDLE_ROW_DESC, visible,
		build: (st: Setting) => st.addButton((b) => b.setButtonText('See the bundle').onClick(() => { window.open(BUNDLE_URL); })) };
}

export const PRO_SUMMARY = 'one note per row with typed properties and a ready-made Base, re-import that updates properties without touching your writing, every sheet of a workbook at once, Excel export of all tables in a note or of a whole folder of notes, and importing every spreadsheet in a folder as Markdown tables';

const httpPost: HttpPost = makePolarPost(async (req) => {
	const res = await requestUrl(req);
	let json: unknown = null;
	try { json = res.json; } catch { json = null; }
	return { status: res.status, json };
});

const browserXml: XmlParser = {
	parse: (s) => {
		const doc = new DOMParser().parseFromString(s, 'application/xml');
		if (doc.getElementsByTagName('parsererror').length) throw new SheetOpenError('Part of this workbook is damaged and could not be read.');
		return doc;
	},
};

const SHEET_EXT = ['xlsx', 'xlsm', 'csv', 'tsv'];
const toBuffer = (u: Uint8Array): ArrayBuffer => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const baseName = (n: string) => n.replace(/\.[^.]+$/, '');

/** Reads a workbook from bytes; CSV/TSV by extension. */
export function readWorkbook(name: string, bytes: Uint8Array, xml: XmlParser, fillMerged: boolean): Workbook {
	const ext = (name.split('.').pop() ?? '').toLowerCase();
	if (ext === 'csv' || ext === 'tsv' || ext === 'txt') return readCsv(new TextDecoder('utf-8').decode(bytes), baseName(name), ext === 'tsv' ? '\t' : undefined);
	if (ext === 'xls') throw new SheetOpenError('Old .xls files are not supported. Open it in Excel, Numbers or LibreOffice, save it as .xlsx, and import that file.');
	if (ext === 'numbers' || ext === 'ods') throw new SheetOpenError('Export this file as .xlsx or .csv first (File → Export in Numbers, File → Save As in LibreOffice).');
	return readXlsx(bytes, xml, { fillMerged });
}

type Mode = 'note' | 'cursor' | 'rows';
export interface ImportChoice { sheet: number | 'all'; mode: Mode; headerRow: boolean; titleColumn: number; keyColumn: number; folder: string; }

type PickItem = { kind: 'vault'; file: TFile } | { kind: 'device' };
class SheetPickerModal extends FuzzySuggestModal<PickItem> {
	constructor(app: App, private files: TFile[], private choose: (i: PickItem) => void) {
		super(app);
		this.setPlaceholder('Choose a spreadsheet in your vault, or a file on this device');
	}
	getItems(): PickItem[] { return [{ kind: 'device' }, ...this.files.map((file) => ({ kind: 'vault' as const, file }))]; }
	getItemText(i: PickItem): string { return i.kind === 'device' ? 'Choose a file on this device… (.xlsx, .csv)' : i.file.path; }
	onChooseItem(i: PickItem): void { this.choose(i); }
	renderSuggestion(m: FuzzyMatch<PickItem>, el: HTMLElement): void { el.setText(this.getItemText(m.item)); }
}

class ImportModal extends Modal {
	private working = false;
	private choice: ImportChoice;
	private previewEl!: HTMLElement;
	private proEl!: HTMLElement;
	private drawRowOptions: () => void = () => {};
	constructor(private plugin: SheetwisePlugin, private name: string, private wb: Workbook, private editor: Editor | null) {
		super(plugin.app);
		const s = plugin.settings;
		this.choice = { sheet: 0, mode: editor ? 'cursor' : 'note', headerRow: s.headerRow, titleColumn: 0, keyColumn: -1, folder: (s.folder ? s.folder + '/' : '') + baseName(name) };
	}

	private rows(): Cell[][] { return trimBlank(this.wb.sheets[this.choice.sheet === 'all' ? 0 : this.choice.sheet].rows); }
	private headers(): string[] { return uniqueHeaders((this.rows()[0] ?? []).map((c) => c.text)); }

	onOpen(): void {
		const { contentEl } = this;
		this.setTitle('Import “' + this.name + '”');
		contentEl.addClass('sheetwise-import');
		const c = this.choice;
		if (this.wb.sheets.length > 1) {
			new Setting(contentEl).setName('Sheet').setDesc(this.wb.sheets.length + ' sheets in this workbook.').addDropdown((d) => {
				this.wb.sheets.forEach((sh, i) => { d.addOption(String(i), sh.name + ' (' + Math.max(0, trimBlank(sh.rows).length - 1) + ' rows)'); });
				d.addOption('all', 'All sheets, one note each (Pro)');
				d.setValue(String(c.sheet)).onChange((v) => { c.sheet = v === 'all' ? 'all' : parseInt(v, 10); this.redraw(); });
			});
		}
		new Setting(contentEl).setName('Import as').addDropdown((d) => {
			if (this.editor) d.addOption('cursor', 'A table at the cursor');
			d.addOption('note', 'A table in a new note');
			d.addOption('rows', 'One note per row, with a Base (Pro)');
			d.setValue(c.mode).onChange((v) => { c.mode = v as Mode; this.redraw(); });
		});
		new Setting(contentEl).setName('First row is the header').addToggle((t) => t.setValue(c.headerRow).onChange((v) => { c.headerRow = v; this.redraw(); }));
		const rowsBox = contentEl.createDiv({ cls: 'sheetwise-rows-options' });
		this.proEl = contentEl.createDiv({ cls: 'sheetwise-pro-box' });
		this.previewEl = contentEl.createDiv({ cls: 'sheetwise-preview' });
		const drawRowOptions = () => {
			rowsBox.empty();
			if (c.mode !== 'rows') return;
			const heads = this.headers();
			new Setting(rowsBox).setName('Note name from column').addDropdown((d) => {
				heads.forEach((h, i) => { d.addOption(String(i), h); });
				d.setValue(String(c.titleColumn)).onChange((v) => { c.titleColumn = parseInt(v, 10); this.redraw(); });
			});
			new Setting(rowsBox).setName('Match existing notes by').setDesc('On a second import, notes are found by this value and only their properties are updated. Your writing below the properties is never changed.')
				.addDropdown((d) => {
					d.addOption('-1', 'Note name');
					heads.forEach((h, i) => { d.addOption(String(i), 'Column “' + h + '”'); });
					d.setValue(String(c.keyColumn)).onChange((v) => { c.keyColumn = parseInt(v, 10); });
				});
			new Setting(rowsBox).setName('Folder').addText((t) => t.setValue(c.folder).onChange((v) => { c.folder = v.trim(); }));
		};
		this.drawRowOptions = drawRowOptions;
		if (this.wb.warnings.length) {
			const ul = contentEl.createEl('ul', { cls: 'sheetwise-warnings' });
			for (const w of this.wb.warnings) ul.createEl('li', { text: w });
		}
		new Setting(contentEl)
			.addButton((b) => b.setButtonText('Cancel').onClick(() => this.close()))
			.addButton((b: ButtonComponent) => b.setButtonText('Import').setCta().onClick(async () => {
				if (this.working) return;
				const needsPro = c.sheet === 'all' || c.mode === 'rows';
				if (needsPro && !this.plugin.isPro()) {
					this.close();
					this.plugin.refusePro(c.mode === 'rows'
						? 'One note per row with typed properties and a Base is part of Sheetwise Pro. A single sheet as a Markdown table is free.'
						: 'Importing every sheet at once is part of Sheetwise Pro. A single sheet as a Markdown table is free.');
					return;
				}
				this.working = true;
				b.setDisabled(true);
				try {
					await this.plugin.runImport(this.name, this.wb, c, this.editor);
					this.close();
				} catch (e) {
					console.error('Sheetwise: import failed', e);
					new Notice('Could not import “' + this.name + '”: ' + ((e as Error).message || String(e)), 10000);
					this.working = false;
					b.setDisabled(false);
				}
			}));
		this.redraw();
	}

	private redraw(): void {
		const c = this.choice;
		this.drawRowOptions();
		this.proEl.empty();
		const needsPro = c.sheet === 'all' || c.mode === 'rows';
		if (needsPro && !this.plugin.isPro()) {
			this.proEl.createEl('p', { text: (c.mode === 'rows' ? 'One note per row with typed properties and a Base' : 'Importing every sheet at once') + ' is part of Sheetwise Pro (' + PRICE_LABEL + ' once). A single sheet as a Markdown table is free.' });
			new Setting(this.proEl).addButton((b) => b.setButtonText('See Sheetwise Pro').onClick(() => { this.close(); this.plugin.openProSettings(); }));
		}
		this.previewEl.empty();
		const rows = this.rows();
		const body = Math.max(0, rows.length - (c.headerRow ? 1 : 0));
		const cols = Math.max(0, ...rows.map((r) => r.length));
		this.previewEl.createEl('p', { cls: 'sheetwise-stats', text: body + ' rows × ' + cols + ' columns' + (c.sheet === 'all' ? ' in the first sheet, ' + this.wb.sheets.length + ' sheets in total' : '') + '.' });
		const pre = this.previewEl.createEl('details');
		pre.createEl('summary', { text: c.mode === 'rows' ? 'Preview the first note' : 'Preview the Markdown' });
		let text: string;
		if (c.mode === 'rows' && c.headerRow) {
			const plan = planRowNotes(rows.slice(0, 2), { folder: c.folder, titleColumn: c.titleColumn, keyColumn: c.keyColumn, sourceName: baseName(this.name) });
			const n = plan.notes[0];
			text = n ? n.path + '\n\n' + frontmatter(n.props) : 'The first data row has no value in the name column.';
		} else text = toMarkdownTable(rows.slice(0, 8), { headerRow: c.headerRow, alignNumbers: this.plugin.settings.alignNumbers }) + (rows.length > 8 ? '\n…' : '');
		pre.createEl('pre', { text });
	}

	onClose(): void { this.contentEl.empty(); }
}

export interface RowsResult { created: number; updated: number; unchanged: number; skipped: number; base: string | null; }

export default class SheetwisePlugin extends Plugin implements TableViewHost {
	settings!: Settings;
	license!: LicenseManager;
	keyStore!: KeyStore;
	deviceCode = '';
	deviceLabel = '';
	/** Pro notice already shown this session. Not saved. */
	proPromptShown = false;

	async onload() {
		await this.loadSettings();
		// Device-local storage when Obsidian has it; otherwise this plugin's data.json (never window.localStorage).
		const store = appLocalStore(this.app) ?? dataJsonDeviceStore(this.settings);
		this.deviceCode = getDeviceCode(store);
		// Written straight to data.json; the key itself stays out of data.json when Keychain holds it.
		if (store.needsSave) await this.saveData({ ...this.settings, license: { ...this.settings.license, key: this.keyStore.keyForDataJson(this.settings.license.key) } });
		this.deviceLabel = buildDeviceLabel(Platform, this.deviceCode);
		this.license = new LicenseManager(this.settings.license, DEFAULT_LICENSE_CONFIG, httpPost, () => Date.now(), async (cache) => {
			this.keyStore.save(cache.key);
			this.settings.license = cache;
			await this.saveSettings();
		}, () => performance.now(), (ms) => new Promise((r) => window.setTimeout(r, ms)));
		this.license.setDeviceLabel(this.deviceLabel);

		this.registerView(CSV_VIEW, (leaf: WorkspaceLeaf) => new CsvTableView(leaf, this));
		this.registerView(XLSX_VIEW, (leaf: WorkspaceLeaf) => new XlsxTableView(leaf, this));
		this.registerExtensions(['xlsx', 'xlsm'], XLSX_VIEW);
		if (this.settings.openTables) this.registerExtensions(['csv', 'tsv'], CSV_VIEW);

		this.addRibbonIcon('sheet', 'Import a spreadsheet', () => this.openPicker());
		this.addCommand({ id: 'import-spreadsheet', name: 'Import a spreadsheet (.xlsx, .csv)', callback: () => this.openPicker() });
		this.addCommand({ id: 'paste-as-table', name: 'Paste spreadsheet cells as a table', editorCallback: (editor) => { void this.pasteFromClipboard(editor); } });
		this.addCommand({ id: 'export-table', name: 'Export the table at the cursor to a spreadsheet',
			editorCheckCallback: (checking, editor, view) => {
				if (!(view instanceof MarkdownView) || !view.file) return false;
				if (!checking) void this.exportTableAtCursor(editor, view.file);
				return true;
			} });
		this.addCommand({ id: 'export-all-tables', name: 'Export all tables in this note to one workbook (Pro)',
			checkCallback: (checking) => {
				const f = this.app.workspace.getActiveFile();
				if (!f || f.extension !== 'md') return false;
				if (!checking) void this.exportAllTables(f);
				return true;
			} });
		this.addCommand({ id: 'export-folder', name: 'Export the current folder\'s notes and properties to a spreadsheet (Pro)',
			checkCallback: (checking) => {
				const f = this.app.workspace.getActiveFile();
				if (!f || !f.parent) return false;
				if (!checking) void this.exportFolder(f.parent);
				return true;
			} });
		this.addCommand({ id: 'sort-table', name: 'Sort the table at the cursor',
			editorCheckCallback: (checking, editor, view) => this.tableCommand(checking, editor, view, () => this.openSortTable(editor)) });
		this.addCommand({ id: 'filter-table', name: 'Filter rows in the table at the cursor',
			editorCheckCallback: (checking, editor, view) => this.tableCommand(checking, editor, view, () => this.openFilterTable(editor)) });
		this.addCommand({ id: 'summarize-table', name: 'Summarize columns in the table at the cursor',
			editorCheckCallback: (checking, editor, view) => this.tableCommand(checking, editor, view, () => this.openSummary(editor)) });
		this.addCommand({ id: 'align-table', name: 'Align the table at the cursor',
			editorCheckCallback: (checking, editor, view) => this.tableCommand(checking, editor, view, () => this.alignTableAtCursor(editor)) });
		this.addCommand({ id: 'copy-table-markdown', name: 'Copy the table at the cursor as a Markdown table',
			editorCheckCallback: (checking, editor, view) => this.tableCommand(checking, editor, view, () => { void this.copyTableAtCursor(editor, 'markdown'); }) });
		this.addCommand({ id: 'copy-table-tsv', name: 'Copy the table at the cursor as spreadsheet cells',
			editorCheckCallback: (checking, editor, view) => this.tableCommand(checking, editor, view, () => { void this.copyTableAtCursor(editor, 'tsv'); }) });
		this.addCommand({ id: 'batch-import-folder', name: 'Import every spreadsheet in the current folder (Pro)',
			checkCallback: (checking) => {
				const f = this.app.workspace.getActiveFile();
				if (!f || !f.parent) return false;
				if (!checking) void this.openBatchImport(f.parent);
				return true;
			} });
		this.addCommand({ id: 'open-pro-settings', name: 'Upgrade to Pro or enter license key', callback: () => this.openProSettings() });
		this.registerEvent(this.app.workspace.on('file-menu', (menu: Menu, file: TAbstractFile) => {
			if (file instanceof TFile && SHEET_EXT.includes(file.extension.toLowerCase())) {
				menu.addItem((item) => item.setTitle('Import with Sheetwise').setIcon('sheet').onClick(() => void this.importVaultFile(file)));
			}
			if (file instanceof TFolder) {
				menu.addItem((item) => item.setTitle('Export notes and properties to a spreadsheet').setIcon('sheet').onClick(() => void this.exportFolder(file)));
				menu.addItem((item) => item.setTitle('Import spreadsheets in this folder').setIcon('sheet').onClick(() => void this.openBatchImport(file)));
			}
		}));
		this.registerEvent(this.app.workspace.on('editor-paste', (evt: ClipboardEvent, editor: Editor) => this.onPaste(evt, editor)));
		this.addSettingTab(new SheetwiseSettingTab(this.app, this));
		if (this.settings.license.key) this.app.workspace.onLayoutReady(() => { void this.license.onLoad(); });
	}

	isPro(): boolean { return this.license.isPro(); }

	openProSettings() {
		const setting = (this.app as unknown as { setting?: { open(): void; openTabById(id: string): void } }).setting;
		if (setting) { setting.open(); setting.openTabById(this.manifest.id); }
		else new Notice('Open Settings → Sheetwise to get Pro or enter a license key.');
	}

	private canShowProPrompt(): boolean {
		return shouldShowProPrompt({
			isPro: this.isPro(),
			dismissed: !!this.settings.proPromptDismissed,
			shownThisSession: this.proPromptShown,
		});
	}

	private dismissProPrompt(): void {
		this.settings.proPromptDismissed = true;
		void this.saveSettings();
	}

	/**
	 * Free user hit a Pro-only command. Show a notice with See Sheetwise Pro;
	 * do not open Settings unless they press that button.
	 */
	refusePro(message: string): void {
		if (!this.canShowProPrompt()) { new Notice(message); return; }
		this.proPromptShown = true;
		let notice: Notice | undefined;
		const fragment = createFragment();
		renderProPrompt(fragment, message, {
			open: () => { notice?.hide(); this.openProSettings(); },
			dismiss: () => { notice?.hide(); this.dismissProPrompt(); },
		});
		notice = new Notice(fragment, 15000);
	}

	/** Success notice; may add the multi-sheet Pro line once per session. */
	private finishImportNotice(message: string, sheetCount: number, singleTable: boolean): void {
		const offer = singleTable ? multiSheetOfferText(sheetCount) : null;
		if (!offer || !this.canShowProPrompt()) {
			new Notice(message);
			if (!this.isPro()) {
				this.settings.freeUseCount = (this.settings.freeUseCount ?? 0) + 1;
				if (shouldShowMilestoneOffer({
					isPro: false,
					dismissed: this.settings.milestoneOfferDismissed,
					freeUseCount: this.settings.freeUseCount,
					threshold: 3,
				})) {
					this.settings.milestoneOfferDismissed = true;
					const mFrag = createFragment();
					let mNotice: Notice | undefined;
					renderMilestoneNotice(mFrag, {
						text: "You've imported 3 spreadsheets with Sheetwise. Pro adds multi-sheet imports, one note per row + Base, batch folder imports & full-folder Excel export — US$9 once, or all 6 FormChime plugins for US$39.",
						proLabel: 'Get Sheetwise Pro',
					}, {
						openPro: () => { mNotice?.hide(); this.openProSettings(); },
						openBundle: () => { mNotice?.hide(); window.open(OBSIDIAN_BUNDLE_URL); },
						dismiss: () => { mNotice?.hide(); },
					});
					mNotice = new Notice(mFrag, 14000);
				}
				void this.saveSettings();
			}
			return;
		}
		this.proPromptShown = true;
		let notice: Notice | undefined;
		const fragment = createFragment();
		fragment.appendText(message);
		renderProPrompt(fragment, offer, {
			open: () => { notice?.hide(); this.openProSettings(); },
			dismiss: () => { notice?.hide(); this.dismissProPrompt(); },
		});
		notice = new Notice(fragment, 15000);
	}

	private activeEditor(): Editor | null {
		return this.app.workspace.getActiveViewOfType(MarkdownView)?.editor ?? null;
	}

	openPicker() {
		const files = this.app.vault.getFiles().filter((f) => SHEET_EXT.includes(f.extension.toLowerCase())).sort((a, b) => b.stat.mtime - a.stat.mtime);
		const editor = this.activeEditor();
		new SheetPickerModal(this.app, files, (item) => {
			if (item.kind === 'vault') void this.importVaultFile(item.file, editor);
			else this.pickDevice(editor);
		}).open();
	}

	pickDevice(editor: Editor | null) {
		activeDocument.querySelectorAll('input.sheetwise-file-input').forEach((el) => el.remove());
		const input = activeDocument.body.createEl('input', { type: 'file', attr: { accept: '.xlsx,.xlsm,.csv,.tsv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,text/csv' }, cls: 'sheetwise-file-input' });
		const cleanup = () => input.remove();
		input.addEventListener('change', () => {
			const f = input.files?.[0];
			cleanup();
			if (!f) return;
			void f.arrayBuffer().then((buf) => this.openWorkbook(f.name, new Uint8Array(buf), editor));
		}, { once: true });
		input.addEventListener('cancel', cleanup, { once: true });
		input.click();
	}

	async importVaultFile(file: TFile, editor: Editor | null = this.activeEditor()) {
		await this.openWorkbook(file.name, new Uint8Array(await this.app.vault.readBinary(file)), editor);
	}

	/** Reads the file and shows the import dialog. Nothing is written until the user presses Import. */
	async openWorkbook(name: string, bytes: Uint8Array, editor: Editor | null): Promise<Workbook | null> {
		try {
			const wb = readWorkbook(name, bytes, browserXml, this.settings.fillMerged);
			new ImportModal(this, name, wb, editor).open();
			return wb;
		} catch (e) {
			if (e instanceof SheetOpenError) new Notice('Could not import “' + name + '”. ' + e.message, 10000);
			else { console.error('Sheetwise: read failed', e); new Notice('Could not import “' + name + '”: ' + ((e as Error).message || String(e)), 10000); }
			return null;
		}
	}

	/** Performs an import. Pro modes refuse without Pro (the dialog is not the only guard). */
	async runImport(name: string, wb: Workbook, c: ImportChoice, editor: Editor | null): Promise<TFile | RowsResult | null> {
		const pro = this.isPro();
		if ((c.sheet === 'all' || c.mode === 'rows') && !pro) { this.refusePro('This import needs Sheetwise Pro.'); return null; }
		const sheets = c.sheet === 'all' ? wb.sheets : [wb.sheets[c.sheet]];
		const topt = { headerRow: c.headerRow, alignNumbers: this.settings.alignNumbers };
		if (c.mode === 'rows') {
			const total: RowsResult = { created: 0, updated: 0, unchanged: 0, skipped: 0, base: null };
			for (const sh of sheets) {
				const folder = sheets.length > 1 ? c.folder + '/' + sh.name : c.folder;
				const plan = planRowNotes(sh.rows, { folder, titleColumn: c.titleColumn, keyColumn: c.keyColumn, sourceName: sheets.length > 1 ? sh.name : baseName(name) });
				const r = await this.writeRowNotes(plan, c.keyColumn >= 0 ? uniqueHeaders((trimBlank(sh.rows)[0] ?? []).map((x) => x.text))[c.keyColumn] : null);
				total.created += r.created; total.updated += r.updated; total.unchanged += r.unchanged; total.skipped += r.skipped; total.base = total.base ?? r.base;
			}
			new Notice('Sheetwise: ' + total.created + ' notes created, ' + total.updated + ' updated, ' + total.unchanged + ' unchanged' + (total.skipped ? ', ' + total.skipped + ' rows without a name skipped' : '') + '.');
			if (total.base && this.settings.openAfter) { const f = this.app.vault.getAbstractFileByPath(total.base); if (f instanceof TFile) await this.app.workspace.getLeaf(false).openFile(f); }
			return total;
		}
		const parts = sheets.map((sh) => ({ name: sh.name, md: toMarkdownTable(sh.rows, topt) }));
		if (c.mode === 'cursor' && editor && sheets.length === 1) {
			insertBlock(editor, parts[0].md);
			this.finishImportNotice('Inserted a table with ' + Math.max(0, trimBlank(sheets[0].rows).length - (c.headerRow ? 1 : 0)) + ' rows.', wb.sheets.length, true);
			return null;
		}
		let first: TFile | null = null;
		for (const p of parts) {
			const title = sheets.length > 1 || wb.sheets.length > 1 ? baseName(name) + ' – ' + p.name : baseName(name);
			const path = await this.freePath((this.settings.folder ? this.settings.folder + '/' : '') + safeFileName(title) + '.md');
			await this.ensureFolder(parentOf(path));
			const f = await this.app.vault.create(path, p.md + '\n');
			first = first ?? f;
		}
		this.finishImportNotice('Imported “' + name + '” as ' + parts.length + (parts.length === 1 ? ' note.' : ' notes.'), wb.sheets.length, parts.length === 1);
		if (first && this.settings.openAfter) await this.app.workspace.getLeaf(false).openFile(first);
		return first;
	}

	/** Creates new notes and updates properties of existing ones. The note body is never rewritten. */
	async writeRowNotes(plan: RowPlan, keyProp: string | null): Promise<RowsResult> {
		const res: RowsResult = { created: 0, updated: 0, unchanged: 0, skipped: plan.skipped, base: null };
		const folder = parentOf(plan.basePath);
		if (folder) await this.ensureFolder(folder);
		const byKey = new Map<string, TFile>();
		if (keyProp) {
			for (const f of this.app.vault.getFiles()) {
				if (f.extension !== 'md' || parentOf(f.path) !== folder) continue;
				const v = this.app.metadataCache.getFileCache(f)?.frontmatter?.[keyProp] as unknown;
				if (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') { const k = String(v).trim(); if (k) byKey.set(k, f); }
			}
		}
		for (const n of plan.notes) {
			const existing = (keyProp ? byKey.get(n.key) : undefined) ?? this.app.vault.getAbstractFileByPath(normalizePath(n.path));
			if (existing instanceof TFile) {
				let changed = false;
				await this.app.fileManager.processFrontMatter(existing, (fm: Record<string, unknown>) => {
					for (const [k, v] of Object.entries(n.props)) {
						if (!sameValue(fm[k], v)) { fm[k] = v; changed = true; }
					}
				});
				if (changed) res.updated++; else res.unchanged++;
				continue;
			}
			await this.app.vault.create(await this.freePath(n.path), frontmatter(n.props));
			res.created++;
		}
		const basePath = normalizePath(plan.basePath);
		if (!this.app.vault.getAbstractFileByPath(basePath)) await this.app.vault.create(basePath, plan.base);
		res.base = basePath;
		return res;
	}

	/* ---------- table at the cursor ---------- */

	private tableCommand(checking: boolean, editor: Editor, view: unknown, run: () => void): boolean {
		if (!(view instanceof MarkdownView) || !view.file) return false;
		if (!this.tableAtCursor(editor)) return false;
		if (!checking) run();
		return true;
	}

	tableAtCursor(editor: Editor): MdTable | null {
		return tableAtLine(editor.getValue(), editor.getCursor().line);
	}

	private writeTable(editor: Editor, table: MdTable, rows: Cell[][], aligned = false): void {
		const md = aligned
			? alignMarkdownTable(toMarkdownTable(rows, { headerRow: true, alignNumbers: this.settings.alignNumbers }))
			: toMarkdownTable(rows, { headerRow: true, alignNumbers: this.settings.alignNumbers });
		const last = editor.getLine(table.end);
		editor.replaceRange(md, { line: table.start, ch: 0 }, { line: table.end, ch: last.length });
	}

	openSortTable(editor: Editor): void {
		const table = this.tableAtCursor(editor);
		if (!table) { new Notice('Put the cursor in a Markdown table first.'); return; }
		const columns = uniqueHeaders((table.rows[0] ?? []).map((c) => c.text));
		new SortTableModal(this.app, columns, (col, dir) => this.applySort(editor, col, dir)).open();
	}

	applySort(editor: Editor, col: number, dir: SortDir): boolean {
		const table = this.tableAtCursor(editor);
		if (!table) { new Notice('Put the cursor in a Markdown table first.'); return false; }
		this.writeTable(editor, table, sortTable(table.rows, col, dir, true));
		return true;
	}

	openFilterTable(editor: Editor): void {
		const table = this.tableAtCursor(editor);
		if (!table) { new Notice('Put the cursor in a Markdown table first.'); return; }
		const total = Math.max(0, table.rows.length - 1);
		new FilterTableModal(this.app, total, (q) => filterTable(table.rows, q, true).matchCount, (q) => { this.applyFilter(editor, q); }).open();
	}

	applyFilter(editor: Editor, query: string): boolean {
		const table = this.tableAtCursor(editor);
		if (!table) { new Notice('Put the cursor in a Markdown table first.'); return false; }
		const filtered = filterTable(table.rows, query, true);
		if (!query.trim()) { new Notice('Type a search first.'); return false; }
		if (!filtered.matchCount) { new Notice('No rows match that search.'); return false; }
		this.writeTable(editor, table, (filtered.header ? [filtered.header] : []).concat(filtered.body));
		new Notice('Kept ' + filtered.matchCount + ' of ' + filtered.total + ' rows.');
		return true;
	}

	openSummary(editor: Editor): void {
		const summary = this.tableSummary(editor);
		if (!summary) { new Notice('Put the cursor in a Markdown table first.'); return; }
		new SummaryModal(this.app, summary.stats, summary.rowCount).open();
	}

	tableSummary(editor: Editor): { stats: ColumnStat[]; rowCount: number } | null {
		const table = this.tableAtCursor(editor);
		if (!table) return null;
		return { stats: columnStats(table.rows, true), rowCount: Math.max(0, table.rows.length - 1) };
	}

	alignTableAtCursor(editor: Editor): boolean {
		const table = this.tableAtCursor(editor);
		if (!table) { new Notice('Put the cursor in a Markdown table first.'); return false; }
		const lines = editor.getValue().split(/\r?\n/).slice(table.start, table.end + 1).join('\n');
		const aligned = alignMarkdownTable(lines);
		const last = editor.getLine(table.end);
		editor.replaceRange(aligned, { line: table.start, ch: 0 }, { line: table.end, ch: last.length });
		return true;
	}

	tableClipboard(editor: Editor, kind: 'markdown' | 'tsv'): string | null {
		const table = this.tableAtCursor(editor);
		if (!table) return null;
		return kind === 'tsv' ? tableToTsv(table.rows) : toMarkdownTable(table.rows, { headerRow: true, alignNumbers: this.settings.alignNumbers });
	}

	async copyTableAtCursor(editor: Editor, kind: 'markdown' | 'tsv'): Promise<boolean> {
		const text = this.tableClipboard(editor, kind);
		if (!text) { new Notice('Put the cursor in a Markdown table first.'); return false; }
		try { await navigator.clipboard.writeText(text); }
		catch { new Notice('Could not copy to the clipboard.'); return false; }
		new Notice(kind === 'tsv' ? 'Copied as spreadsheet cells.' : 'Copied as a Markdown table.');
		return true;
	}

	/* ---------- batch folder import ---------- */

	spreadsheetsIn(folder: TFolder): TFile[] {
		return folder.children.filter((f): f is TFile => f instanceof TFile && SHEET_EXT.includes(f.extension.toLowerCase()))
			.sort((a, b) => a.path.localeCompare(b.path));
	}

	async previewBatch(folder: TFolder): Promise<BatchPreview> {
		const files = this.spreadsheetsIn(folder);
		const first = files[0];
		if (!first) return { files, previewName: '', previewMarkdown: '', previewStats: '' };
		try {
			const wb = readWorkbook(first.name, new Uint8Array(await this.app.vault.readBinary(first)), browserXml, this.settings.fillMerged);
			const rows = trimBlank(wb.sheets[0].rows);
			const body = Math.max(0, rows.length - (this.settings.headerRow ? 1 : 0));
			const cols = Math.max(0, ...rows.map((r) => r.length));
			return {
				files, previewName: first.name,
				previewMarkdown: toMarkdownTable(rows.slice(0, 8), { headerRow: this.settings.headerRow, alignNumbers: this.settings.alignNumbers }) + (rows.length > 8 ? '\n…' : ''),
				previewStats: body + ' rows × ' + cols + ' columns' + (wb.sheets.length > 1 ? ', first of ' + wb.sheets.length + ' sheets' : '') + '.',
			};
		} catch (e) {
			return { files, previewName: first.name, previewMarkdown: '', previewStats: (e as Error).message || String(e) };
		}
	}

	async openBatchImport(folder: TFolder): Promise<void> {
		const preview = await this.previewBatch(folder);
		new BatchImportModal(this.app, preview, this.isPro(), (file) => { void this.importVaultFile(file); }, async () => { await this.runBatchImport(folder); }, () => this.openProSettings(), () => this.refusePro('Importing every spreadsheet in a folder is part of Sheetwise Pro. You can still import files one by one for free.')).open();
	}

	/** Writes one Markdown table note per spreadsheet. Refuses without Pro and never overwrites. */
	async runBatchImport(folder: TFolder): Promise<number> {
		if (!this.isPro()) { this.refusePro('Importing every spreadsheet in a folder is part of Sheetwise Pro. You can still import files one by one for free.'); return 0; }
		const files = this.spreadsheetsIn(folder);
		if (!files.length) { new Notice('This folder has no spreadsheets.'); return 0; }
		let n = 0;
		for (const file of files) {
			try {
				const wb = readWorkbook(file.name, new Uint8Array(await this.app.vault.readBinary(file)), browserXml, this.settings.fillMerged);
				const md = toMarkdownTable(wb.sheets[0].rows, { headerRow: this.settings.headerRow, alignNumbers: this.settings.alignNumbers });
				const path = await this.freePath((this.settings.folder ? this.settings.folder + '/' : '') + safeFileName(file.basename) + '.md');
				await this.ensureFolder(parentOf(path));
				await this.app.vault.create(path, md + '\n');
				n++;
			} catch (e) {
				new Notice('Could not import “' + file.name + '”: ' + ((e as Error).message || String(e)), 8000);
			}
		}
		new Notice('Imported ' + n + (n === 1 ? ' spreadsheet' : ' spreadsheets') + ' as Markdown tables.');
		return n;
	}

	/* ---------- paste ---------- */

	onPaste(evt: ClipboardEvent, editor: Editor): void {
		if (!this.settings.convertPaste || evt.defaultPrevented || !evt.clipboardData) return;
		const rows = clipboardRows(evt.clipboardData.getData('text/html'), evt.clipboardData.getData('text/plain'));
		if (!rows || rows.length < 2 || Math.max(...rows.map((r) => r.length)) < 2) return;
		evt.preventDefault();
		insertBlock(editor, toMarkdownTable(rows, { headerRow: this.settings.headerRow, alignNumbers: this.settings.alignNumbers }));
	}

	async pasteFromClipboard(editor: Editor) {
		let html = '';
		let text = '';
		try {
			const items = await navigator.clipboard.read();
			for (const it of items) {
				if (it.types.includes('text/html')) html = await (await it.getType('text/html')).text();
				if (it.types.includes('text/plain')) text = await (await it.getType('text/plain')).text();
			}
		} catch { try { text = await navigator.clipboard.readText(); } catch { /* no clipboard access */ } }
		const rows = clipboardRows(html, text);
		if (!rows || !rows.length) { new Notice('The clipboard has no spreadsheet cells. Copy cells in Excel, Google Sheets, Numbers or LibreOffice first.'); return; }
		insertBlock(editor, toMarkdownTable(rows, { headerRow: this.settings.headerRow, alignNumbers: this.settings.alignNumbers }));
	}

	/* ---------- export ---------- */

	async exportTableAtCursor(editor: Editor, file: TFile): Promise<TFile | null> {
		const tables = findTables(editor.getValue());
		if (!tables.length) { new Notice('This note has no Markdown table.'); return null; }
		const line = editor.getCursor().line;
		const t = tables.find((x) => line >= x.start && line <= x.end) ?? tables[0];
		return this.saveExport(file, [{ name: file.basename, rows: t.rows, header: true }], file.basename + ' table');
	}

	async exportAllTables(file: TFile): Promise<TFile | null> {
		if (!this.isPro()) { this.refusePro('Exporting all tables at once is part of Sheetwise Pro. The table at the cursor exports for free.'); return null; }
		const tables = findTables(await this.app.vault.cachedRead(file));
		if (!tables.length) { new Notice('This note has no Markdown table.'); return null; }
		return this.saveExport(file, tables.map((t, i) => ({ name: 'Table ' + (i + 1), rows: t.rows, header: true })), file.basename + ' tables', true);
	}

	async exportFolder(folder: TFolder): Promise<TFile | null> {
		if (!this.isPro()) { this.refusePro('Exporting a folder of notes is part of Sheetwise Pro.'); return null; }
		const notes = folder.children.filter((f): f is TFile => f instanceof TFile && f.extension === 'md')
			.sort((a, b) => a.basename.localeCompare(b.basename))
			.map((f) => ({ name: f.basename, props: (this.app.metadataCache.getFileCache(f)?.frontmatter ?? {}) }));
		if (!notes.length) { new Notice('This folder has no notes.'); return null; }
		const name = folder.isRoot() ? this.app.vault.getName() : folder.name;
		const anchor = folder.children.find((f): f is TFile => f instanceof TFile) ?? null;
		return this.saveExport(anchor, [{ name, rows: notesToRows(notes), header: true }], name, true, folder.isRoot() ? '' : folder.path);
	}

	private async saveExport(near: TFile | null, sheets: OutSheet[], title: string, forceXlsx = false, dir?: string): Promise<TFile> {
		const xlsx = forceXlsx || sheets.length > 1 || this.settings.exportFormat === 'xlsx';
		const folder = dir ?? (near ? parentOf(near.path) : '');
		const path = await this.freePath((folder ? folder + '/' : '') + safeFileName(title) + (xlsx ? '.xlsx' : '.csv'));
		const f = xlsx ? await this.app.vault.createBinary(path, toBuffer(writeXlsx(sheets))) : await this.app.vault.create(path, writeCsv(sheets[0].rows));
		new Notice('Saved “' + path + '”. Open it in Excel, Numbers, LibreOffice or Google Sheets.');
		return f;
	}

	/* ---------- vault helpers ---------- */

	async freePath(p: string): Promise<string> {
		const path = normalizePath(p);
		const exists = (x: string) => !!this.app.vault.getAbstractFileByPath(x);
		if (!exists(path)) return path;
		const dot = path.lastIndexOf('.');
		for (let i = 1; ; i++) { const c = path.slice(0, dot) + ' ' + i + path.slice(dot); if (!exists(c)) return c; }
	}

	async ensureFolder(path: string) {
		if (!path) return;
		let current = '';
		for (const part of normalizePath(path).split('/')) {
			current = current ? current + '/' + part : part;
			const existing = this.app.vault.getAbstractFileByPath(current);
			if (!existing) await this.app.vault.createFolder(current);
			else if (!(existing instanceof TFolder)) throw new Error('“' + current + '” is a file, so it can\'t be used as a folder.');
		}
	}

	async loadSettings() {
		const raw = ((await this.loadData()) ?? {}) as Partial<Settings>;
		this.settings = { ...DEFAULTS, ...raw, license: { ...EMPTY_LICENSE, ...(raw.license ?? {}) } };
		this.keyStore = selectKeyStore(this.app);
		this.settings.license.key = this.keyStore.load(this.settings.license.key);
	}

	async saveSettings() {
		await this.saveData({ ...this.settings, license: { ...this.settings.license, key: this.keyStore.keyForDataJson(this.settings.license.key) } });
	}
}

/* ---------- small helpers ---------- */

export function clipboardRows(html: string, text: string): Cell[][] | null {
	if (html && /<table/i.test(html)) {
		const doc = new DOMParser().parseFromString(html, 'text/html');
		const rows = readHtmlTable(doc);
		if (rows && rows.length) return rows;
	}
	if (text && text.includes('\t')) return readCsv(text, 'clipboard', '\t').sheets[0].rows;
	if (text && text.trim() && !text.includes('|')) return readCsv(text, 'clipboard', '\t').sheets[0].rows;
	return null;
}

function insertBlock(editor: Editor, md: string) {
	const cur = editor.getCursor('from');
	const line = editor.getLine(cur.line);
	const before = cur.ch > 0 && line.slice(0, cur.ch).trim() ? '\n\n' : cur.line > 0 && editor.getLine(cur.line - 1).trim() ? '\n' : '';
	editor.replaceSelection(before + md + '\n');
}

function parentOf(p: string): string { return p.includes('/') ? p.slice(0, p.lastIndexOf('/')) : ''; }
function safeFileName(s: string): string { return s.replace(/[\\/:*?"<>|#^[\]]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120) || 'Spreadsheet'; }
function sameValue(a: unknown, b: PropValue): boolean {
	if (a === undefined || a === null || a === '') return b === null || b === '';
	if (typeof a === 'string' || typeof a === 'number' || typeof a === 'boolean') return String(a) === String(b);
	return JSON.stringify(a) === JSON.stringify(b);
}

/** One settings row. The same rows feed getSettingDefinitions() (Obsidian 1.13+) and display() (older). */
interface Row { name: string; desc?: string; visible?: () => boolean; build?: (st: Setting) => unknown }
interface Section { heading?: string; rows: Row[] }

class SheetwiseSettingTab extends PluginSettingTab {
	private buyGate: BuyGate | null = null;
	private consent: ConsentState | null = null;
	private keyDraft = '';
	constructor(app: App, private plugin: SheetwisePlugin) { super(app, plugin); }

	hide(): void { this.buyGate = null; this.consent = null; }

	private refresh(): void {
		if (requireApiVersion('1.13.0')) this.update();
		else this.renderLegacy();
	}

	private proRows(): Row[] {
		const lic = this.plugin.license;
		const pro = lic.isPro();
		const rows: Row[] = [];
		const status = pro ? 'Pro is active. Works offline for ' + lic.graceDaysLeft() + ' more day' + (lic.graceDaysLeft() === 1 ? '' : 's') + '.'
			: lic.state.status === 'invalid' ? 'Pro is locked: this key isn\'t active.' : 'You\'re on the free version. Opening spreadsheets as tables, importing a sheet as a Markdown table, converting pasted cells, table search and summaries, and exporting the table at the cursor are free.';
		rows.push({ name: 'Status', desc: lic.state.message ? status + ' ' + lic.state.message : status,
			build: () => {
				if (!CHECKOUT_READY || pro) return;
				const gate = this.buyGate ?? (this.buyGate = new BuyGate(obsidianHttpGetJson));
				void gate.ensure(() => this.refresh());
			} });
		const gateState = () => this.buyGate?.current ?? 'unknown';
		if (!pro) {
			rows.push({
				name: 'Free vs Pro',
				build: (st) => {
					renderComparisonTable(st.infoEl, {
						proTitle: 'Sheetwise Pro (US$9 once)',
						freeItems: [
							'Open Excel & CSV files as interactive tables',
							'Import a single sheet as a Markdown table',
							'Paste cells as Markdown tables & search/summarize',
							'Export the table at cursor to .xlsx or CSV',
						],
						proItems: [
							'Import all sheets of a workbook at once',
							'Import rows as one note per row + Obsidian Base',
							'Batch import a whole folder of spreadsheets',
							'Export all tables in a note or folder to .xlsx',
						],
					});
				},
			});
		}
		const buyRows: Row[] = [
			{ name: 'Sheetwise Pro', desc: 'Adds ' + PRO_SUMMARY + '. ' + PRICE_LABEL + ' once. Not on sale yet.', visible: () => !pro && !CHECKOUT_READY },
			{ name: 'Checking region…', visible: () => CHECKOUT_READY && !pro && gateState() === 'unknown' },
			{ name: 'Sheetwise Pro', desc: 'Couldn\'t check your region. Reopen settings later to try again.', visible: () => CHECKOUT_READY && !pro && gateState() === 'error' },
			{ name: 'Get Sheetwise Pro', desc: 'Adds ' + PRO_SUMMARY + '. ' + PRICE_LABEL + ' once (plus tax), all future updates, 5 devices, 14-day refund; not sold in Japan.',
				visible: () => CHECKOUT_READY && !pro && gateState() === 'show',
				build: (st) => {
					st.infoEl.querySelectorAll('.iw-consent-block').forEach((e) => e.remove());
					const consent = this.consent = new ConsentState();
					const openUrl = (u: string) => { window.open(u); };
					const { block } = buildConsentBlock(st.infoEl, consent, () => openCheckoutIfConsented(consent, CHECKOUT_URL, (u) => {
						if (!CHECKOUT_READY) { new Notice('Sheetwise Pro is not on sale yet.'); return; }
						openUrl(u);
					}), openUrl);
					const bundleRow = appendBundleButton(st.infoEl, openUrl);
					return () => { block.remove(); bundleRow.remove(); };
				} },
		];
		const keyFirst = !!lic.state.key;
		if (!keyFirst) rows.push(...buyRows);
		// Bundle entry in the Pro upgrade area, for free users only (no popup).
		rows.push(bundleRow(() => !pro));
		rows.push({ name: 'This device', visible: () => !!lic.state.key, desc: 'Device code ' + this.plugin.deviceCode + '. In the Polar customer portal this device is listed as "' + this.plugin.deviceLabel + '".' });
		this.keyDraft = lic.state.key;
		rows.push({ name: 'License key',
			desc: (this.plugin.keyStore.kind === 'keychain' ? 'Kept in Obsidian Keychain, not in your vault. '
				: 'Your Obsidian version has no Keychain, so the key is kept in plain text in this plugin\'s data.json. Update Obsidian to 1.11.4 or later to keep it in Keychain. ')
				+ 'Sent only to Polar (api.polar.sh) when you press Activate, then at most once a day.',
			build: (st) => st
				.addText((t) => { t.inputEl.type = 'password'; t.setPlaceholder('License key').setValue(this.keyDraft).onChange((v) => { this.keyDraft = v.trim(); }); })
				.addButton((b) => b.setButtonText('Activate').setCta().onClick(async () => {
					if (!this.keyDraft) { new Notice('Paste your license key first.'); return; }
					b.setDisabled(true);
					try {
						await lic.activate(this.keyDraft, this.plugin.deviceLabel);
						if (lic.isPro()) new Notice('Sheetwise Pro activated! All Pro features are now unlocked.');
						else new Notice(`Couldn't activate license key: ${lic.state.message || 'Please check the key and try again.'}`, 8000);
					} finally {
						b.setDisabled(false);
						this.refresh();
					}
				}))
				.addButton((b) => b.setButtonText('Remove').onClick(async () => { await lic.clear(); new Notice('License key removed.'); this.refresh(); })) });
		if (pro || lic.state.status === 'invalid' || (lic.state.key && lic.state.message)) {
			rows.push({
				name: 'License status',
				build: (st) => {
					renderLicenseFeedback(st.infoEl, {
						isPro: pro,
						status: lic.state.status,
						message: lic.state.message ?? '',
						graceDaysLeft: lic.graceDaysLeft(),
						hasKey: !!lic.state.key,
					});
				},
			});
		}
		if (keyFirst) rows.push(...buyRows);
		return rows;
	}

	private sections(): Section[] {
		const s = this.plugin.settings;
		const save = () => this.plugin.saveSettings();
		const general: Row[] = [
			{ name: 'Import a spreadsheet', desc: 'Choose an .xlsx or .csv file in your vault or on this device.',
				build: (st) => st.addButton((b) => b.setButtonText('Import…').onClick(() => this.plugin.openPicker())) },
			{ name: 'Folder for imported notes', desc: 'New table notes and row notes go here. Leave empty to use the vault root.',
				build: (st) => st.addText((t) => t.setPlaceholder('Vault root').setValue(s.folder).onChange(async (v) => { s.folder = v.trim(); await save(); })) },
			{ name: 'First row is the header', desc: 'Off: every row is data and columns are named Column 1, Column 2…',
				build: (st) => st.addToggle((t) => t.setValue(s.headerRow).onChange(async (v) => { s.headerRow = v; await save(); })) },
			{ name: 'Convert pasted spreadsheet cells', desc: 'Cells copied from Excel, Google Sheets, Numbers or LibreOffice become a Markdown table when you paste. Single cells and normal text paste as usual.',
				build: (st) => st.addToggle((t) => t.setValue(s.convertPaste).onChange(async (v) => { s.convertPaste = v; await save(); })) },
			{ name: 'Repeat merged cells', desc: 'A merged cell\'s value is copied into every cell it covered, so each row stays complete.',
				build: (st) => st.addToggle((t) => t.setValue(s.fillMerged).onChange(async (v) => { s.fillMerged = v; await save(); })) },
			{ name: 'Right-align number columns',
				build: (st) => st.addToggle((t) => t.setValue(s.alignNumbers).onChange(async (v) => { s.alignNumbers = v; await save(); })) },
			{ name: 'Export a single table as', desc: 'Exports with several sheets are always .xlsx.',
				build: (st) => st.addDropdown((d) => d.addOption('xlsx', 'Excel workbook (.xlsx)').addOption('csv', 'CSV (.csv)').setValue(s.exportFormat).onChange(async (v) => { s.exportFormat = v as 'xlsx' | 'csv'; await save(); })) },
			{ name: 'Open the result after import',
				build: (st) => st.addToggle((t) => t.setValue(s.openAfter).onChange(async (v) => { s.openAfter = v; await save(); })) },
			{ name: 'Open .csv and .tsv files as tables', desc: 'Shows a searchable table with a frozen header and column summaries. Turn off to open those files as text. Reload the plugin after changing this. Workbooks (.xlsx) always open as tables.',
				build: (st) => st.addToggle((t) => t.setValue(s.openTables).onChange(async (v) => { s.openTables = v; await save(); })) },
		];
		const more: Row[] = MORE_PLUGINS.map((p) => ({
			name: p.name, desc: p.desc,
			build: (st: Setting) => st.addButton((b) => b.setButtonText('View').onClick(() => { window.open('obsidian://show-plugin?id=' + p.id); })),
		}));
		more.push(bundleRow());
		return [{ rows: general }, { heading: 'Pro', rows: this.proRows() }, { heading: 'More from FormChime', rows: more }];
	}

	private static fill(st: Setting, r: Row): void | (() => void) {
		st.setName(r.name);
		if (r.desc) st.setDesc(r.desc);
		const cleanup = r.build?.(st);
		return typeof cleanup === 'function' ? cleanup as () => void : undefined;
	}

	getSettingDefinitions(): SettingDefinitionItem[] {
		return this.sections().map((sec): SettingDefinitionGroup => ({
			type: 'group',
			heading: sec.heading,
			items: sec.rows.map((r) => ({ name: r.name, desc: r.desc, visible: r.visible, render: (st: Setting) => SheetwiseSettingTab.fill(st, r) })),
		}));
	}

	display(): void { this.renderLegacy(); }

	private renderLegacy(): void {
		const { containerEl: el } = this;
		el.empty();
		el.addClass('sheetwise-settings');
		for (const sec of this.sections()) {
			if (sec.heading) new Setting(el).setName(sec.heading).setHeading();
			for (const r of sec.rows) if (!r.visible || r.visible()) SheetwiseSettingTab.fill(new Setting(el), r);
		}
	}
}
