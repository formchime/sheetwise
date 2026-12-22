/**
 * Dialogs for Markdown-table commands and for batch folder import.
 */
import { App, ButtonComponent, Modal, Notice, Setting, TFile } from 'obsidian';
import { PRICE_LABEL } from './license/consent';
import { ColumnStat, matchLabel, SortDir } from './tableOps';

export class SortTableModal extends Modal {
	constructor(app: App, private columns: string[], private apply: (col: number, dir: SortDir) => void) { super(app); }
	onOpen(): void {
		this.setTitle('Sort the table at the cursor');
		let col = 0;
		let dir: SortDir = 'asc';
		new Setting(this.contentEl).setName('Column').addDropdown((d) => {
			this.columns.forEach((h, i) => { d.addOption(String(i), h); });
			d.setValue('0').onChange((v) => { col = parseInt(v, 10); });
		});
		new Setting(this.contentEl).setName('Order').addDropdown((d) => {
			d.addOption('asc', 'A to Z, smallest first');
			d.addOption('desc', 'Z to A, largest first');
			d.setValue('asc').onChange((v) => { dir = v as SortDir; });
		});
		new Setting(this.contentEl)
			.addButton((b) => b.setButtonText('Cancel').onClick(() => this.close()))
			.addButton((b: ButtonComponent) => b.setButtonText('Sort').setCta().onClick(() => { this.apply(col, dir); this.close(); }));
	}
	onClose(): void { this.contentEl.empty(); }
}

export class FilterTableModal extends Modal {
	constructor(app: App, private total: number, private count: (q: string) => number, private apply: (q: string) => void) { super(app); }
	onOpen(): void {
		this.setTitle('Filter rows in the table at the cursor');
		let query = '';
		const stats = this.contentEl.createEl('p', { cls: 'sheetwise-stats', text: matchLabel(this.total, this.total, '') });
		new Setting(this.contentEl).setName('Keep rows that contain').setDesc('Matches any cell, ignoring upper and lower case. The header row stays.').addText((t) => {
			t.setPlaceholder('Search').onChange((v) => { query = v; stats.setText(matchLabel(this.count(v), this.total, v)); });
			t.inputEl.addClass('sheetwise-search');
		});
		new Setting(this.contentEl)
			.addButton((b) => b.setButtonText('Cancel').onClick(() => this.close()))
			.addButton((b: ButtonComponent) => b.setButtonText('Keep matching rows').setCta().onClick(() => {
				if (!query.trim()) { new Notice('Type a search first.'); return; }
				if (!this.count(query)) { new Notice('No rows match that search.'); return; }
				this.apply(query);
				this.close();
			}));
	}
	onClose(): void { this.contentEl.empty(); }
}

export class SummaryModal extends Modal {
	constructor(app: App, private stats: ColumnStat[], private rowCount: number) { super(app); }
	onOpen(): void {
		this.setTitle('Column summary');
		this.contentEl.createEl('p', { cls: 'sheetwise-stats', text: this.rowCount + (this.rowCount === 1 ? ' data row.' : ' data rows.') });
		const table = this.contentEl.createEl('table', { cls: 'sheetwise-summary-table' });
		const hr = table.createEl('thead').createEl('tr');
		['Column', 'Filled', 'Unique', 'Sum', 'Average', 'Min', 'Max'].forEach((h) => hr.createEl('th', { text: h }));
		const body = table.createEl('tbody');
		for (const s of this.stats) {
			const tr = body.createEl('tr');
			tr.createEl('td', { text: s.name });
			tr.createEl('td', { text: String(s.filled) });
			tr.createEl('td', { text: String(s.unique) });
			tr.createEl('td', { text: s.numeric && s.sum !== undefined ? String(s.sum) : '—' });
			tr.createEl('td', { text: s.numeric && s.avg !== undefined ? String(s.avg) : '—' });
			tr.createEl('td', { text: s.numeric && s.min !== undefined ? String(s.min) : '—' });
			tr.createEl('td', { text: s.numeric && s.max !== undefined ? String(s.max) : '—' });
		}
	}
	onClose(): void { this.contentEl.empty(); }
}

export interface BatchPreview {
	files: TFile[];
	previewName: string;
	previewMarkdown: string;
	previewStats: string;
}

export class BatchImportModal extends Modal {
	private working = false;
	constructor(
		app: App,
		private preview: BatchPreview,
		private isPro: boolean,
		private importOne: (file: TFile) => void,
		private importAll: () => Promise<void>,
		private seePro: () => void,
		private needPro: () => void,
	) { super(app); }

	onOpen(): void {
		this.setTitle('Import spreadsheets in this folder');
		const { contentEl } = this;
		contentEl.addClass('sheetwise-import');
		if (!this.preview.files.length) {
			contentEl.createEl('p', { text: 'This folder has no .xlsx, .xlsm, .csv or .tsv files.' });
			new Setting(contentEl).addButton((b) => b.setButtonText('Close').onClick(() => this.close()));
			return;
		}
		contentEl.createEl('p', { cls: 'sheetwise-stats', text: this.preview.files.length + (this.preview.files.length === 1 ? ' spreadsheet' : ' spreadsheets') + ' in this folder. Nothing is written until you import.' });
		const ul = contentEl.createEl('ul', { cls: 'sheetwise-batch-list' });
		for (const f of this.preview.files) {
			const li = ul.createEl('li');
			li.createSpan({ text: f.path });
			const b = li.createEl('button', { text: 'Import this file' });
			b.addEventListener('click', () => { this.close(); this.importOne(f); });
		}
		if (this.preview.previewMarkdown) {
			const pre = contentEl.createEl('details');
			pre.createEl('summary', { text: 'Preview “' + this.preview.previewName + '” as a Markdown table' });
			pre.createEl('p', { cls: 'sheetwise-stats', text: this.preview.previewStats });
			pre.createEl('pre', { text: this.preview.previewMarkdown });
		}
		if (!this.isPro) {
			const box = contentEl.createDiv({ cls: 'sheetwise-pro-box' });
			box.createEl('p', { text: 'Importing every spreadsheet in a folder at once is part of Sheetwise Pro (' + PRICE_LABEL + ' once). You can still import files one by one for free, and this preview writes nothing.' });
			new Setting(box).addButton((b) => b.setButtonText('See Sheetwise Pro').onClick(() => { this.close(); this.seePro(); }));
		}
		new Setting(contentEl)
			.addButton((b) => b.setButtonText('Cancel').onClick(() => this.close()))
			.addButton((b: ButtonComponent) => b.setButtonText(this.isPro ? 'Import all as Markdown tables' : 'Import all (Pro)').setCta().onClick(async () => {
				if (this.working) return;
				if (!this.isPro) { this.close(); this.needPro(); return; }
				this.working = true;
				b.setDisabled(true);
				try { await this.importAll(); this.close(); }
				catch (e) {
					new Notice('Could not import the folder: ' + ((e as Error).message || String(e)), 10000);
					this.working = false;
					b.setDisabled(false);
				}
			}));
	}

	onClose(): void { this.contentEl.empty(); }
}
