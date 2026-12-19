/**
 * In-vault table views: CSV/TSV open as editable tables, XLSX/XLSM as read-only tables.
 * Search, frozen header, column stats and duplicate highlighting stay on the device.
 */
import { FileView, Notice, TextFileView, TFile, WorkspaceLeaf } from 'obsidian';
import { toMarkdownTable } from './markdown';
import { readXlsx, trimBlank, Workbook } from './sheet';
import { SheetOpenError } from './zip';
import { XmlParser } from './xml';
import {
	addGridColumn, addGridRow, cellsFromGrid, 	columnStats, compareCells, DISPLAY_ROW_CAP, duplicateRowIndexes, filterTable,
	matchLabel, parseGrid, popUndo, pushUndo, rowMatches, serializeGrid, setGridCell, sortGrid, statFooter, tableToTsv,
} from './tableOps';

export const CSV_VIEW = 'sheetwise-csv';
export const XLSX_VIEW = 'sheetwise-xlsx';

export interface TableViewHost {
	settings: { headerRow: boolean; alignNumbers: boolean; fillMerged: boolean };
	importVaultFile(file: TFile): Promise<void>;
}

const xmlParser = (): XmlParser => ({
	parse: (s) => {
		const doc = new DOMParser().parseFromString(s, 'application/xml');
		if (doc.getElementsByTagName('parsererror').length) throw new SheetOpenError('Part of this workbook is damaged and could not be read.');
		return doc;
	},
});

interface PaneState {
	query: string;
	sortCol: number;
	sortDir: 'asc' | 'desc';
	sheet: number;
}

class TablePane {
	state: PaneState = { query: '', sortCol: -1, sortDir: 'asc', sheet: 0 };
	private searchEl: HTMLInputElement | null = null;
	private matchEl: HTMLElement | null = null;
	private wrapEl: HTMLElement | null = null;
	private statusEl: HTMLElement | null = null;
	constructor(
		private contentEl: HTMLElement,
		private host: TableViewHost,
		private opts: {
			editable: boolean;
			getRows: () => ReturnType<typeof cellsFromGrid>;
			getFile: () => TFile | null;
			getWorkbook: () => Workbook | null;
			onEdit?: (r: number, c: number, value: string) => void;
			onAddRow?: () => void;
			onAddColumn?: () => void;
			onUndo?: () => void;
			onRedo?: () => void;
			onSaveSort?: (col: number, dir: 'asc' | 'desc') => void;
			onSheet?: (i: number) => void;
			onOpenText?: () => void;
		},
	) {}

	resetSearch(): void { this.state.query = ''; this.state.sortCol = -1; this.state.sortDir = 'asc'; }

	render(): void {
		const keep = this.searchEl && this.contentEl.contains(this.searchEl) ? { start: this.searchEl.selectionStart, end: this.searchEl.selectionEnd } : null;
		this.contentEl.empty();
		this.contentEl.addClass('sheetwise-table-view');
		const file = this.opts.getFile();
		const wb = this.opts.getWorkbook();
		const toolbar = this.contentEl.createDiv({ cls: 'sheetwise-table-toolbar' });
		this.searchEl = toolbar.createEl('input', { cls: 'sheetwise-search', attr: { type: 'search', placeholder: 'Search rows', 'aria-label': 'Search rows' } });
		this.searchEl.value = this.state.query;
		this.searchEl.addEventListener('input', () => { this.state.query = this.searchEl?.value ?? ''; this.redrawBody(); });
		this.matchEl = toolbar.createSpan({ cls: 'sheetwise-match-count' });
		const actions = toolbar.createDiv({ cls: 'sheetwise-table-actions' });
		this.button(actions, 'Copy as Markdown table', () => { void this.copyMarkdown(); });
		this.button(actions, 'Copy as spreadsheet cells', () => { void this.copyTsv(); });
		if (file) this.button(actions, 'Import with Sheetwise', () => { void this.host.importVaultFile(file); });
		if (this.opts.editable) {
			this.button(actions, 'Add row', () => this.opts.onAddRow?.());
			this.button(actions, 'Add column', () => this.opts.onAddColumn?.());
			this.button(actions, 'Undo', () => this.opts.onUndo?.());
			this.button(actions, 'Redo', () => this.opts.onRedo?.());
			if (this.state.sortCol >= 0 && this.opts.onSaveSort) this.button(actions, 'Save sorted order', () => this.opts.onSaveSort?.(this.state.sortCol, this.state.sortDir));
		}
		if (this.opts.onOpenText) this.button(actions, 'Open as text', () => this.opts.onOpenText?.());
		if (wb && wb.sheets.length > 1) {
			const tabs = this.contentEl.createDiv({ cls: 'sheetwise-sheet-tabs' });
			wb.sheets.forEach((sh, i) => {
				const b = tabs.createEl('button', { cls: 'sheetwise-sheet-tab' + (i === this.state.sheet ? ' is-active' : ''), text: sh.name });
				b.addEventListener('click', () => { this.state.sheet = i; this.opts.onSheet?.(i); });
			});
		}
		this.wrapEl = this.contentEl.createDiv({ cls: 'sheetwise-table-wrap' });
		this.statusEl = this.contentEl.createDiv({ cls: 'sheetwise-table-status' });
		this.redrawBody();
		if (keep && this.searchEl) {
			this.searchEl.focus();
			if (keep.start !== null && keep.end !== null) this.searchEl.setSelectionRange(keep.start, keep.end);
		}
		this.contentEl.onkeydown = (evt: KeyboardEvent) => this.onKey(evt);
	}

	private button(parent: HTMLElement, label: string, click: () => void): void {
		const b = parent.createEl('button', { text: label });
		b.addEventListener('click', click);
	}

	private displayRows(): { rows: ReturnType<typeof cellsFromGrid>; sourceIndex: number[]; matchCount: number; total: number } {
		const raw = this.opts.getRows();
		const headerRow = this.host.settings.headerRow;
		const header = headerRow && raw.length ? raw[0] : null;
		const body = headerRow ? raw.slice(1) : raw.slice();
		let order = body.map((_r, i) => i);
		if (this.state.sortCol >= 0) {
			const sign = this.state.sortDir === 'desc' ? -1 : 1;
			order = order.slice().sort((a, b) => {
				const c = compareCells(body[a]?.[this.state.sortCol], body[b]?.[this.state.sortCol]);
				if (c !== 0) {
					const aEmpty = !body[a]?.[this.state.sortCol] || body[a][this.state.sortCol].kind === 'empty' || body[a][this.state.sortCol].text.trim() === '';
					const bEmpty = !body[b]?.[this.state.sortCol] || body[b][this.state.sortCol].kind === 'empty' || body[b][this.state.sortCol].text.trim() === '';
					if (aEmpty || bEmpty) return c;
					return c * sign;
				}
				return a - b;
			});
		}
		const matched = order.filter((i) => rowMatches(body[i] ?? [], this.state.query));
		const shownBody = matched.slice(0, DISPLAY_ROW_CAP).map((i) => body[i]);
		const shown = (header ? [header] : []).concat(shownBody);
		const sourceIndex = (header ? [-1] : []).concat(matched.slice(0, DISPLAY_ROW_CAP));
		return { rows: shown, sourceIndex, matchCount: matched.length, total: body.length };
	}

	redrawBody(): void {
		const wrap = this.wrapEl;
		const status = this.statusEl;
		if (!wrap || !status) return;
		wrap.empty();
		const headerRow = this.host.settings.headerRow;
		const raw = this.opts.getRows();
		if (!raw.length) {
			wrap.createEl('p', { cls: 'sheetwise-table-empty', text: 'This file has no rows.' });
			if (this.matchEl) this.matchEl.setText('0 rows');
			status.setText('');
			return;
		}
		const view = this.displayRows();
		if (this.matchEl) this.matchEl.setText(matchLabel(view.matchCount, view.total, this.state.query));
		const table = wrap.createEl('table', { cls: 'sheetwise-table' });
		const width = Math.max(0, ...view.rows.map((r) => r.length), ...raw.map((r) => r.length));
		const headNames = headerRow && raw.length ? raw[0] : Array.from({ length: width }, (_v, i) => ({ kind: 'string' as const, text: 'Column ' + (i + 1) }));
		const thead = table.createEl('thead');
		const hr = thead.createEl('tr');
		for (let c = 0; c < width; c++) {
			const th = hr.createEl('th', { text: headNames[c]?.text || 'Column ' + (c + 1) });
			th.setAttr('title', 'Sort by this column');
			if (this.state.sortCol === c) th.addClass(this.state.sortDir === 'asc' ? 'is-sorted-asc' : 'is-sorted-desc');
			th.addEventListener('click', () => {
				if (this.state.sortCol === c) this.state.sortDir = this.state.sortDir === 'asc' ? 'desc' : 'asc';
				else { this.state.sortCol = c; this.state.sortDir = 'asc'; }
				this.render();
			});
		}
		const tbody = table.createEl('tbody');
		const bodyRows = headerRow ? view.rows.slice(1) : view.rows;
		const bodyIndex = headerRow ? view.sourceIndex.slice(1) : view.sourceIndex;
		const shownDups = duplicateRowIndexes(raw, headerRow);
		const bodyDup = (bodyIndex: number) => shownDups.has(headerRow ? bodyIndex + 1 : bodyIndex);
		bodyRows.forEach((row, i) => {
			const tr = tbody.createEl('tr');
			const original = bodyIndex[i] ?? i;
			if (bodyDup(original)) tr.addClass('is-duplicate');
			for (let c = 0; c < width; c++) {
				const cell = row[c];
				const td = tr.createEl('td', { text: cell?.text ?? '' });
				if (cell?.kind === 'number') td.addClass('is-number');
				if (this.opts.editable) {
					td.addClass('is-editable');
					td.setAttr('tabindex', '0');
					td.addEventListener('click', () => this.beginEdit(td, headerRow ? original + 1 : original, c, cell?.text ?? ''));
				}
			}
		});
		const statsSource = this.state.query.trim()
			? (headerRow && raw.length ? [raw[0], ...filterTable(raw, this.state.query, headerRow).body] : filterTable(raw, this.state.query, false).body)
			: raw;
		const stats = columnStats(statsSource, headerRow);
		const tfoot = table.createEl('tfoot');
		const fr = tfoot.createEl('tr');
		stats.forEach((st) => { fr.createEl('td', { text: statFooter(st), cls: 'sheetwise-stat' }); });
		const extra = view.matchCount > DISPLAY_ROW_CAP ? ' Showing the first ' + DISPLAY_ROW_CAP + ' matching rows.' : '';
		const dupCount = duplicateRowIndexes(raw, headerRow).size;
		status.setText((dupCount ? dupCount + ' duplicate rows highlighted. ' : '') + extra);
		if (view.matchCount > DISPLAY_ROW_CAP) {
			wrap.createEl('p', { cls: 'sheetwise-table-empty', text: 'Showing the first ' + DISPLAY_ROW_CAP + ' of ' + view.matchCount + ' matching rows. Search to narrow the list.' });
		}
	}

	private beginEdit(td: HTMLElement, r: number, c: number, value: string): void {
		if (!this.opts.onEdit || r < 0) return;
		td.empty();
		const input = td.createEl('input', { cls: 'sheetwise-cell-input', attr: { type: 'text' } });
		input.value = value;
		input.focus();
		input.select();
		let done = false;
		const commit = (move?: 'down' | 'right') => {
			if (done) return;
			done = true;
			this.opts.onEdit?.(r, c, input.value);
			if (move) this.focusNeighbour(r, c, move);
		};
		input.addEventListener('keydown', (evt: KeyboardEvent) => {
			if (evt.key === 'Enter') { evt.preventDefault(); commit('down'); }
			else if (evt.key === 'Tab') { evt.preventDefault(); commit('right'); }
			else if (evt.key === 'Escape') { evt.preventDefault(); done = true; this.redrawBody(); }
		});
		input.addEventListener('blur', () => commit());
	}

	private focusNeighbour(r: number, c: number, move: 'down' | 'right'): void {
		const rows = this.opts.getRows();
		const nr = move === 'down' ? r + 1 : r;
		const nc = move === 'right' ? c + 1 : c;
		if (nr >= rows.length || nc >= (rows[0]?.length ?? 0)) return;
		window.setTimeout(() => {
			const body = this.wrapEl?.querySelector('tbody');
			const headerRow = this.host.settings.headerRow;
			const visual = headerRow ? nr - 1 : nr;
			const tr = body?.children[visual];
			const td = tr?.children[nc] as HTMLElement | undefined;
			td?.click();
		}, 0);
	}

	private visibleTable(): ReturnType<typeof cellsFromGrid> {
		const raw = this.opts.getRows();
		const headerRow = this.host.settings.headerRow;
		const filtered = filterTable(raw, this.state.query, headerRow);
		return (filtered.header ? [filtered.header] : []).concat(filtered.body);
	}

	private async copyMarkdown(): Promise<void> {
		const md = toMarkdownTable(trimBlank(this.visibleTable()), { headerRow: this.host.settings.headerRow, alignNumbers: this.host.settings.alignNumbers });
		if (!md) { new Notice('There is nothing to copy.'); return; }
		await writeClipboard(md);
		new Notice('Copied as a Markdown table.');
	}

	private async copyTsv(): Promise<void> {
		const tsv = tableToTsv(this.visibleTable());
		if (!tsv) { new Notice('There is nothing to copy.'); return; }
		await writeClipboard(tsv);
		new Notice('Copied as spreadsheet cells.');
	}

	private onKey(evt: KeyboardEvent): void {
		const key = evt.key.toLowerCase();
		if ((evt.ctrlKey || evt.metaKey) && key === 'f') {
			evt.preventDefault();
			this.searchEl?.focus();
			this.searchEl?.select();
		}
		if (!this.opts.editable) return;
		if ((evt.ctrlKey || evt.metaKey) && key === 'z' && !evt.shiftKey) { evt.preventDefault(); this.opts.onUndo?.(); }
		if ((evt.ctrlKey || evt.metaKey) && (key === 'y' || (key === 'z' && evt.shiftKey))) { evt.preventDefault(); this.opts.onRedo?.(); }
	}
}

async function writeClipboard(text: string): Promise<void> {
	try { await navigator.clipboard.writeText(text); }
	catch { new Notice('Could not copy to the clipboard.'); }
}

export class CsvTableView extends TextFileView {
	private grid: string[][] = [];
	private delimiter = ',';
	private undo: string[][][] = [];
	private redo: string[][][] = [];
	private dirty = false;
	private pane: TablePane;

	constructor(leaf: WorkspaceLeaf, private host: TableViewHost) {
		super(leaf);
		this.pane = new TablePane(this.contentEl, host, {
			editable: true,
			getRows: () => cellsFromGrid(this.grid),
			getFile: () => this.file,
			getWorkbook: () => null,
			onEdit: (r, c, value) => this.edit(r, c, value),
			onAddRow: () => this.mutate(addGridRow(this.grid)),
			onAddColumn: () => this.mutate(addGridColumn(this.grid)),
			onUndo: () => this.undoEdit(),
			onRedo: () => this.redoEdit(),
			onSaveSort: (col, dir) => { this.pane.state.sortCol = -1; this.mutate(sortGrid(this.grid, col, dir, this.host.settings.headerRow)); },
			onOpenText: () => { void this.openAsText(); },
		});
	}

	getViewType(): string { return CSV_VIEW; }
	getDisplayText(): string { return this.file?.name ?? 'Table'; }
	getIcon(): string { return 'sheet'; }

	getViewData(): string { return this.dirty ? serializeGrid(this.grid, this.delimiter) : this.data; }

	setViewData(data: string, clear: boolean): void {
		this.data = data;
		const parsed = parseGrid(data, this.file?.extension.toLowerCase() === 'tsv' ? '\t' : undefined);
		this.grid = parsed.grid;
		this.delimiter = parsed.delimiter;
		if (clear) { this.undo = []; this.redo = []; this.dirty = false; this.pane.resetSearch(); }
		this.pane.render();
	}

	clear(): void {
		this.grid = [];
		this.undo = [];
		this.redo = [];
		this.dirty = false;
		this.contentEl.empty();
	}

	private snapshot(): void {
		this.undo = pushUndo(this.undo, this.grid);
		this.redo = [];
	}

	private mutate(next: string[][]): void {
		this.snapshot();
		this.grid = next;
		this.dirty = true;
		this.requestSave();
		this.pane.render();
	}

	private edit(r: number, c: number, value: string): void {
		if ((this.grid[r]?.[c] ?? '') === value) { this.pane.redrawBody(); return; }
		this.mutate(setGridCell(this.grid, r, c, value));
	}

	private undoEdit(): void {
		const popped = popUndo(this.undo);
		if (!popped.grid) return;
		this.redo = pushUndo(this.redo, this.grid);
		this.undo = popped.stack;
		this.grid = popped.grid;
		this.dirty = true;
		this.requestSave();
		this.pane.render();
	}

	private redoEdit(): void {
		const popped = popUndo(this.redo);
		if (!popped.grid) return;
		this.undo = pushUndo(this.undo, this.grid);
		this.redo = popped.stack;
		this.grid = popped.grid;
		this.dirty = true;
		this.requestSave();
		this.pane.render();
	}

	private async openAsText(): Promise<void> {
		if (!this.file) return;
		await this.leaf.setViewState({ type: 'markdown', state: { file: this.file.path, mode: 'source' } });
	}
}

export class XlsxTableView extends FileView {
	private wb: Workbook | null = null;
	private sheet = 0;
	private pane: TablePane;

	constructor(leaf: WorkspaceLeaf, private host: TableViewHost) {
		super(leaf);
		this.pane = new TablePane(this.contentEl, host, {
			editable: false,
			getRows: () => this.wb?.sheets[this.sheet]?.rows ?? [],
			getFile: () => this.file,
			getWorkbook: () => this.wb,
			onSheet: (i) => { this.sheet = i; this.pane.state.sheet = i; this.pane.render(); },
		});
	}

	getViewType(): string { return XLSX_VIEW; }
	getDisplayText(): string { return this.file?.name ?? 'Workbook'; }
	getIcon(): string { return 'sheet'; }
	canAcceptExtension(extension: string): boolean { return extension === 'xlsx' || extension === 'xlsm'; }

	async onLoadFile(file: TFile): Promise<void> {
		this.sheet = 0;
		this.pane.resetSearch();
		this.pane.state.sheet = 0;
		try {
			const bytes = new Uint8Array(await this.app.vault.readBinary(file));
			this.wb = readXlsx(bytes, xmlParser(), { fillMerged: this.host.settings.fillMerged });
			this.pane.render();
		} catch (e) {
			this.wb = null;
			this.contentEl.empty();
			this.contentEl.addClass('sheetwise-table-view');
			const msg = e instanceof SheetOpenError ? e.message : ((e as Error).message || String(e));
			this.contentEl.createEl('p', { cls: 'sheetwise-table-empty', text: 'Could not open “' + file.name + '”. ' + msg });
		}
	}

	async onUnloadFile(_file: TFile): Promise<void> {
		this.wb = null;
		this.contentEl.empty();
	}
}
