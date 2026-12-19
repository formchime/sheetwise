/**
 * Table operations used by the in-vault table view and by Markdown-table commands.
 * Pure: no obsidian import, so every helper is unit-tested in Node.
 */
import { findTables, toMarkdownTable, uniqueHeaders, TableOptions } from './markdown';
import { Cell, EMPTY, cleanNumber, detectDelimiter, parseCsv, typeText } from './sheet';
import { writeCsv } from './xlsxWrite';

export const DISPLAY_ROW_CAP = 5000;
export const UNDO_LIMIT = 50;

export type SortDir = 'asc' | 'desc';

export interface FilterResult {
	header: Cell[] | null;
	body: Cell[][];
	/** Original body-row indexes of the matching rows. */
	bodyIndexes: number[];
	matchCount: number;
	total: number;
}

export interface ColumnStat {
	name: string;
	filled: number;
	empty: number;
	unique: number;
	numeric: boolean;
	sum?: number;
	avg?: number;
	min?: number;
	max?: number;
}

export interface GridParse { grid: string[][]; delimiter: string; }

const cloneGrid = (grid: string[][]): string[][] => grid.map((r) => r.slice());

/** Makes every row the same width so the table view and CSV writer stay rectangular. */
export function rectangular(grid: string[][]): string[][] {
	const width = Math.max(0, ...grid.map((r) => r.length));
	return grid.map((r) => {
		const row = r.slice();
		while (row.length < width) row.push('');
		return row;
	});
}

export function parseGrid(text: string, delimiter?: string): GridParse {
	const d = delimiter ?? detectDelimiter(text);
	return { grid: rectangular(parseCsv(text, d)), delimiter: d };
}

/** CSV/TSV text from a string grid. Dates stay as typed; quoting follows RFC 4180. */
export function serializeGrid(grid: string[][], delimiter: string): string {
	if (!grid.length) return '';
	const rows = rectangular(grid).map((r) => r.map((t) => typeText(t)));
	return writeCsv(rows, delimiter);
}

export function cellsFromGrid(grid: string[][]): Cell[][] {
	return rectangular(grid).map((r) => r.map(typeText));
}

export function gridFromCells(rows: Cell[][]): string[][] {
	return rows.map((r) => r.map((c) => c.text));
}

export function rowMatches(row: Cell[], query: string): boolean {
	const q = query.trim().toLowerCase();
	if (!q) return true;
	return row.some((c) => (c.text ?? '').toLowerCase().includes(q) || (c.link ?? '').toLowerCase().includes(q));
}

/** Live search across every cell of each body row. An empty query keeps every row. */
export function filterTable(rows: Cell[][], query: string, headerRow: boolean): FilterResult {
	const header = headerRow && rows.length ? rows[0] : null;
	const body = headerRow ? rows.slice(1) : rows.slice();
	const bodyIndexes: number[] = [];
	const matched: Cell[][] = [];
	body.forEach((r, i) => {
		if (rowMatches(r, query)) { matched.push(r); bodyIndexes.push(i); }
	});
	return { header, body: matched, bodyIndexes, matchCount: matched.length, total: body.length };
}

export function matchLabel(matchCount: number, total: number, query: string): string {
	if (!query.trim()) return total + (total === 1 ? ' row' : ' rows');
	return matchCount + ' of ' + total + (total === 1 ? ' row' : ' rows');
}

function headerNames(rows: Cell[][], headerRow: boolean, width: number): string[] {
	if (headerRow && rows.length) return uniqueHeaders(Array.from({ length: width }, (_v, i) => rows[0][i]?.text ?? ''));
	return Array.from({ length: width }, (_v, i) => 'Column ' + (i + 1));
}

function numericValue(c: Cell | undefined): number | null {
	if (!c || c.kind === 'empty') return null;
	if (c.kind === 'number' && c.num !== undefined && isFinite(c.num)) return c.num;
	if (c.kind === 'number') {
		const n = Number(c.text.replace(/,/g, ''));
		return isFinite(n) ? n : null;
	}
	return null;
}

/** Count, unique and filled for every column; sum/avg/min/max when every filled cell is numeric. */
export function columnStats(rows: Cell[][], headerRow: boolean): ColumnStat[] {
	const width = Math.max(0, ...rows.map((r) => r.length));
	if (!width) return [];
	const names = headerNames(rows, headerRow, width);
	const body = headerRow ? rows.slice(1) : rows;
	return names.map((name, i) => {
		const values = body.map((r) => r[i] ?? EMPTY);
		const filledCells = values.filter((c) => c.kind !== 'empty' && c.text.trim() !== '');
		const unique = new Set(filledCells.map((c) => c.text)).size;
		const nums = filledCells.map(numericValue);
		const numeric = filledCells.length > 0 && nums.every((n) => n !== null);
		const stat: ColumnStat = { name, filled: filledCells.length, empty: values.length - filledCells.length, unique, numeric };
		if (numeric) {
			const ns = nums.filter((n): n is number => n !== null);
			const sum = ns.reduce((a, b) => a + b, 0);
			stat.sum = sum;
			stat.avg = sum / ns.length;
			stat.min = Math.min(...ns);
			stat.max = Math.max(...ns);
		}
		return stat;
	});
}

export function formatStat(n: number): string {
	return cleanNumber(n);
}

export function statFooter(stat: ColumnStat): string {
	const bits = [stat.filled + ' filled'];
	if (stat.unique !== stat.filled) bits.push(stat.unique + ' unique');
	if (stat.numeric && stat.sum !== undefined && stat.avg !== undefined && stat.min !== undefined && stat.max !== undefined) {
		bits.push('sum ' + formatStat(stat.sum), 'avg ' + formatStat(stat.avg), 'min ' + formatStat(stat.min), 'max ' + formatStat(stat.max));
	}
	return bits.join(' · ');
}

export function compareCells(a: Cell | undefined, b: Cell | undefined): number {
	const left = a ?? EMPTY;
	const right = b ?? EMPTY;
	const le = left.kind === 'empty' || left.text.trim() === '';
	const re = right.kind === 'empty' || right.text.trim() === '';
	if (le && re) return 0;
	if (le) return 1;
	if (re) return -1;
	if (left.kind === 'number' && right.kind === 'number' && left.num !== undefined && right.num !== undefined) return left.num - right.num;
	if (left.kind === 'date' && right.kind === 'date') return (left.iso ?? left.text).localeCompare(right.iso ?? right.text);
	if (left.kind === 'bool' && right.kind === 'bool') return Number(!!left.bool) - Number(!!right.bool);
	return left.text.localeCompare(right.text, undefined, { numeric: true, sensitivity: 'base' });
}

/** Stable sort of body rows. Empty cells sink to the bottom in both directions. */
export function sortTable(rows: Cell[][], col: number, dir: SortDir, headerRow: boolean): Cell[][] {
	if (!rows.length) return [];
	const header = headerRow ? [rows[0]] : [];
	const body = (headerRow ? rows.slice(1) : rows.slice()).map((r, i) => ({ r, i }));
	const sign = dir === 'desc' ? -1 : 1;
	body.sort((a, b) => {
		const c = compareCells(a.r[col], b.r[col]);
		if (c !== 0) {
			const aEmpty = !a.r[col] || a.r[col].kind === 'empty' || a.r[col].text.trim() === '';
			const bEmpty = !b.r[col] || b.r[col].kind === 'empty' || b.r[col].text.trim() === '';
			if (aEmpty || bEmpty) return c;
			return c * sign;
		}
		return a.i - b.i;
	});
	return header.concat(body.map((x) => x.r));
}

function rowKey(row: Cell[]): string {
	return row.map((c) => c.text).join('\0');
}

/** Indexes in `rows` of body rows that appear more than once. The header is never marked. */
export function duplicateRowIndexes(rows: Cell[][], headerRow: boolean): Set<number> {
	const start = headerRow ? 1 : 0;
	const seen = new Map<string, number[]>();
	for (let i = start; i < rows.length; i++) {
		const k = rowKey(rows[i] ?? []);
		const list = seen.get(k);
		if (list) list.push(i); else seen.set(k, [i]);
	}
	const out = new Set<number>();
	for (const list of seen.values()) if (list.length > 1) for (const i of list) out.add(i);
	return out;
}

/** Tab-separated cells for pasting into Excel, Google Sheets, Numbers or LibreOffice. */
export function tableToTsv(rows: Cell[][]): string {
	return rows.map((r) => r.map((c) => c.text.replace(/\t/g, ' ').replace(/\r\n|\r|\n/g, ' ')).join('\t')).join('\n');
}

function splitAligned(line: string): string[] {
	let s = line.trim();
	if (s.startsWith('|')) s = s.slice(1);
	if (s.endsWith('|') && !s.endsWith('\\|')) s = s.slice(0, -1);
	const out: string[] = [];
	let cur = '';
	let code = false;
	for (let i = 0; i < s.length; i++) {
		const ch = s[i];
		if (ch === '\\' && i + 1 < s.length) { cur += ch + s[i + 1]; i++; continue; }
		if (ch === '\x60') code = !code;
		if (ch === '|' && !code) { out.push(cur.trim()); cur = ''; continue; }
		cur += ch;
	}
	out.push(cur.trim());
	return out;
}

function padCell(text: string, width: number, alignRight: boolean): string {
	const n = Math.max(0, width - text.length);
	return alignRight ? ' '.repeat(n) + text : text + ' '.repeat(n);
}

function isDelimCell(s: string): boolean {
	return /^:?-+:?$/.test(s.trim());
}

/** Pads every cell so the pipes of a Markdown table line up in the source. */
export function alignMarkdownTable(md: string): string {
	const lines = md.replace(/\r\n/g, '\n').split('\n').filter((l, i, a) => !(i === a.length - 1 && l === ''));
	if (lines.length < 2) return md;
	const rows = lines.map(splitAligned);
	const width = Math.max(...rows.map((r) => r.length));
	const cols = Array.from({ length: width }, (_v, i) => Math.max(3, ...rows.map((r) => (r[i] ?? '').length)));
	const delim = rows[1] ?? [];
	const right = delim.map((c) => /^-+:$/.test(c.trim()) && !/^:-+:$/.test(c.trim()));
	return rows.map((r, ri) => {
		const cells = Array.from({ length: width }, (_v, i) => {
			const raw = r[i] ?? '';
			if (ri === 1 && isDelimCell(raw)) {
				const w = cols[i];
				if (/^:-+:$/.test(raw.trim())) return ':' + '-'.repeat(Math.max(1, w - 2)) + ':';
				if (/^-+:$/.test(raw.trim())) return '-'.repeat(Math.max(1, w - 1)) + ':';
				if (/^:-+$/.test(raw.trim())) return ':' + '-'.repeat(Math.max(1, w - 1));
				return '-'.repeat(w);
			}
			return padCell(raw, cols[i], !!right[i]);
		});
		return '| ' + cells.join(' | ') + ' |';
	}).join('\n');
}

export function tableMarkdown(rows: Cell[][], o: TableOptions, aligned: boolean): string {
	const md = toMarkdownTable(rows, o);
	return aligned ? alignMarkdownTable(md) : md;
}

/** Replaces one table (0-based inclusive line range) and leaves the rest of the note untouched. */
export function replaceTableLines(md: string, start: number, end: number, table: string): string {
	const nl = md.includes('\r\n') ? '\r\n' : '\n';
	const lines = md.split(/\r?\n/);
	const next = lines.slice(0, start).concat(table.split('\n'), lines.slice(end + 1));
	return next.join(nl);
}

export function tableAtLine(md: string, line: number) {
	const tables = findTables(md);
	if (!tables.length) return null;
	return tables.find((t) => line >= t.start && line <= t.end) ?? tables[0];
}

export function pushUndo(stack: string[][][], grid: string[][]): string[][][] {
	const next = stack.concat([cloneGrid(grid)]);
	return next.length > UNDO_LIMIT ? next.slice(next.length - UNDO_LIMIT) : next;
}

export function popUndo(stack: string[][][]): { stack: string[][][]; grid: string[][] | null } {
	if (!stack.length) return { stack, grid: null };
	const next = stack.slice(0, -1);
	return { stack: next, grid: cloneGrid(stack[stack.length - 1]) };
}

export function setGridCell(grid: string[][], r: number, c: number, value: string): string[][] {
	const next = rectangular(grid).map((row) => row.slice());
	while (next.length <= r) next.push(Array.from({ length: next[0]?.length ?? c + 1 }, () => ''));
	while (next[r].length <= c) {
		for (const row of next) while (row.length <= c) row.push('');
	}
	next[r][c] = value;
	return next;
}

export function addGridRow(grid: string[][]): string[][] {
	const next = rectangular(grid);
	const width = Math.max(1, next[0]?.length ?? 1);
	next.push(Array.from({ length: width }, () => ''));
	return next;
}

export function addGridColumn(grid: string[][]): string[][] {
	const next = rectangular(grid);
	if (!next.length) return [['']];
	return next.map((r) => r.concat(['']));
}

export function sortGrid(grid: string[][], col: number, dir: SortDir, headerRow: boolean): string[][] {
	return gridFromCells(sortTable(cellsFromGrid(grid), col, dir, headerRow));
}
