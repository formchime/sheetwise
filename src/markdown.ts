/**
 * Markdown side: build GFM tables from cells, parse tables back into cells, and plan one note per row
 * with typed properties plus a .base file. Pure: no obsidian import.
 */
import { Cell, EMPTY, trimBlank, typeText } from './sheet';

/* ---------------- cells -> Markdown table ---------------- */

export function escapeCell(text: string): string {
	return text
		.replace(/\\/g, '\\\\')
		.replace(/\|/g, '\\|')
		.replace(/\r\n|\r|\n/g, '<br>')
		.replace(/^\s+|\s+$/g, '');
}

function linkText(c: Cell): string {
	const t = escapeCell(c.text);
	if (!c.link) return t;
	const label = t.replace(/[[\]]/g, (m) => '\\' + m) || c.link;
	return '[' + label + '](' + c.link.replace(/ /g, '%20').replace(/\)/g, '%29') + ')';
}

export interface TableOptions { headerRow: boolean; alignNumbers: boolean; }

/**
 * GFM table. Empty header cells get "Column N" (a table whose first row has blanks must still render).
 * With headerRow=false a generated header (Column 1, Column 2…) is used and every row is data.
 */
export function toMarkdownTable(input: Cell[][], o: TableOptions = { headerRow: true, alignNumbers: true }): string {
	const rows = trimBlank(input);
	if (!rows.length) return '';
	const width = Math.max(...rows.map((r) => r.length));
	const head = o.headerRow ? rows[0] : Array.from({ length: width }, (_v, i) => ({ kind: 'string' as const, text: 'Column ' + (i + 1) }));
	const body = o.headerRow ? rows.slice(1) : rows;
	const headers = uniqueHeaders(Array.from({ length: width }, (_v, i) => head[i]?.text ?? ''));
	const numeric = headers.map((_h, i) => o.alignNumbers && body.length > 0 && body.every((r) => !r[i] || r[i].kind === 'empty' || r[i].kind === 'number'));
	const line = (cells: string[]) => '| ' + cells.join(' | ') + ' |';
	const out = [line(headers.map(escapeCell)), line(numeric.map((n) => (n ? '---:' : '---')))];
	for (const r of body) out.push(line(Array.from({ length: width }, (_v, i) => linkText(r[i] ?? EMPTY))));
	return out.join('\n');
}

/** Blank or repeated header names become "Column N" / "Name 2" so every column has a distinct name. */
export function uniqueHeaders(raw: string[]): string[] {
	const seen = new Map<string, number>();
	return raw.map((h, i) => {
		let name = h.replace(/\s+/g, ' ').trim() || 'Column ' + (i + 1);
		const key = name.toLowerCase();
		const n = seen.get(key) ?? 0;
		seen.set(key, n + 1);
		if (n) name = name + ' ' + (n + 1);
		return name;
	});
}

/* ---------------- Markdown table -> cells ---------------- */

export interface MdTable { start: number; end: number; rows: Cell[][]; }

function splitRow(line: string): string[] {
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
		if (ch === '|' && !code) { out.push(cur); cur = ''; continue; }
		cur += ch;
	}
	out.push(cur);
	return out.map((c) => c.trim());
}
const DELIM = /^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$/;

/** Finds GFM tables (header + delimiter row) outside fenced code blocks. Line numbers are 0-based, end inclusive. */
export function findTables(md: string): MdTable[] {
	const lines = md.split(/\r?\n/);
	const out: MdTable[] = [];
	let fence: string | null = null;
	for (let i = 0; i < lines.length; i++) {
		const l = lines[i];
		const f = /^\s*(\x60{3,}|~{3,})/.exec(l);
		if (f) { if (!fence) fence = f[1][0]; else if (f[1][0] === fence) fence = null; continue; }
		if (fence) continue;
		if (!l.includes('|') || i + 1 >= lines.length || !DELIM.test(lines[i + 1]) || !lines[i + 1].includes('-')) continue;
		const header = splitRow(l);
		if (splitRow(lines[i + 1]).length !== header.length) continue;
		const rows: Cell[][] = [header.map(mdCell)];
		let j = i + 2;
		for (; j < lines.length && lines[j].trim() !== '' && lines[j].includes('|'); j++) {
			const cells = splitRow(lines[j]);
			rows.push(Array.from({ length: header.length }, (_v, k) => mdCell(cells[k] ?? '')));
		}
		out.push({ start: i, end: j - 1, rows });
		i = j - 1;
	}
	return out;
}

/** One Markdown cell: unescape, <br> to line break, [text](url) and [[link|alias]] to plain text (+ link). */
export function mdCell(raw: string): Cell {
	let link: string | undefined;
	let s = raw.replace(/<br\s*\/?>/gi, '\n');
	const ml = /^\[((?:\\.|[^\]])*)\]\(([^)\s]+)\)$/.exec(s.trim());
	if (ml) { link = ml[2].replace(/%20/g, ' '); s = ml[1]; }
	s = s.replace(/\[\[([^\]|]+)\|([^\]]+)\]\]/g, '$2').replace(/\[\[([^\]]+)\]\]/g, '$1');
	s = s.replace(/\\([\\|[\]*_\x60#])/g, '$1');
	const strip = s.replace(/^\*\*(.*)\*\*$/s, '$1');
	const c = typeText(strip);
	return link && /^(https?:|mailto:)/i.test(link) ? { ...(c.kind === 'empty' ? { kind: 'string' as const, text: link } : c), link } : c;
}

/* ---------------- one note per row ---------------- */

export interface RowNotesOptions {
	folder: string;
	/** Index of the column used for note names. */
	titleColumn: number;
	/** Index of a column with unique IDs used to match notes on re-import, or -1 to match by note name. */
	keyColumn: number;
	sourceName: string;
}
export interface RowNote { path: string; name: string; props: Record<string, PropValue>; key: string; }
export type PropValue = string | number | boolean | null;
export interface RowPlan { notes: RowNote[]; columns: string[]; skipped: number; basePath: string; base: string; }

const BAD = /[\\/:*?"<>|#^[\]]/g;
export function safeName(s: string, fallback: string): string {
	const n = s.replace(/\r?\n/g, ' ').replace(BAD, ' ').replace(/\s+/g, ' ').trim().replace(/^\.+/, '').slice(0, 120).trim();
	return n || fallback;
}
/** Property names: Obsidian accepts most text, but we avoid characters that break YAML keys and Bases formulas. */
export function propName(h: string): string {
	return h.replace(/[:#[\]{}"',|>&*!%@\x60]/g, ' ').replace(/\s+/g, ' ').trim() || 'value';
}
function propValue(c: Cell): PropValue {
	switch (c.kind) {
		case 'empty': return null;
		case 'number': return c.num ?? Number(c.text);
		case 'bool': return !!c.bool;
		case 'date': return c.iso ?? c.text;
		default: if (!c.text.trim()) return null;
			return c.link && c.text !== c.link ? '[' + c.text + '](' + c.link + ')' : c.text;
	}
}

export function planRowNotes(input: Cell[][], o: RowNotesOptions): RowPlan {
	const rows = trimBlank(input);
	const headers = uniqueHeaders((rows[0] ?? []).map((c) => c.text)).map(propName);
	const columns = uniqueHeaders(headers);
	const notes: RowNote[] = [];
	const used = new Map<string, number>();
	let skipped = 0;
	const folder = o.folder.replace(/\/+$/, '');
	rows.slice(1).forEach((r, idx) => {
		const titleCell = r[o.titleColumn];
		const raw = titleCell && titleCell.kind !== 'empty' ? titleCell.text : '';
		if (!raw.trim()) { skipped++; return; }
		let name = safeName(raw, 'Row ' + (idx + 2));
		const k = name.toLowerCase();
		const n = used.get(k) ?? 0;
		used.set(k, n + 1);
		if (n) name = name + ' ' + (n + 1);
		const props: Record<string, PropValue> = {};
		columns.forEach((col, i) => { if (i !== o.titleColumn) props[col] = propValue(r[i] ?? EMPTY); });
		const keyCell = o.keyColumn >= 0 ? r[o.keyColumn] : undefined;
		notes.push({ path: (folder ? folder + '/' : '') + name + '.md', name, props, key: keyCell && keyCell.kind !== 'empty' ? keyCell.text.trim() : name });
	});
	const baseName = safeName(o.sourceName, 'Table');
	const basePath = (folder ? folder + '/' : '') + baseName + '.base';
	return { notes, columns: columns.filter((_c, i) => i !== o.titleColumn), skipped, basePath, base: buildBase(folder, columns.filter((_c, i) => i !== o.titleColumn)) };
}

export function yamlScalar(v: PropValue): string {
	if (v === null) return '';
	if (typeof v === 'number' || typeof v === 'boolean') return String(v);
	if (/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2})?)?$/.test(v)) return v;
	return JSON.stringify(v);
}
export function yamlKey(k: string): string {
	return /^[A-Za-z_][\w -]*$/.test(k) && !/ $/.test(k) ? k : JSON.stringify(k);
}
export function frontmatter(props: Record<string, PropValue>): string {
	const lines = Object.entries(props).map(([k, v]) => yamlKey(k) + ':' + (v === null ? '' : ' ' + yamlScalar(v)));
	return '---\n' + lines.join('\n') + '\n---\n';
}

/** A Bases file listing the notes of the import folder as a table, columns in spreadsheet order. */
export function buildBase(folder: string, columns: string[]): string {
	const q = (s: string) => JSON.stringify(s);
	const lines = [
		'filters:',
		'  and:',
		'    - file.inFolder(' + q(folder || '/') + ')',
		'    - file.ext == "md"',
		'views:',
		'  - type: table',
		'    name: Table',
		'    order:',
		'      - file.name',
		...columns.map((c) => '      - ' + (/^[A-Za-z_][\w]*$/.test(c) ? c : q(c))),
	];
	return lines.join('\n') + '\n';
}

/* ---------------- notes -> rows (export a folder) ---------------- */

/** Rows for a folder export: one row per note, note name first, then every property seen (first-seen order). */
export function notesToRows(notes: Array<{ name: string; props: Record<string, unknown> }>): Cell[][] {
	const cols: string[] = [];
	for (const n of notes) for (const k of Object.keys(n.props)) if (k !== 'position' && !cols.includes(k)) cols.push(k);
	const toCell = (v: unknown): Cell => {
		if (v === null || v === undefined || v === '') return EMPTY;
		if (typeof v === 'number') return { kind: 'number', num: v, text: String(v) };
		if (typeof v === 'boolean') return { kind: 'bool', bool: v, text: v ? 'TRUE' : 'FALSE' };
		if (Array.isArray(v)) return { kind: 'string' as const, text: v.map((x) => String(x)).join(', ') };
		if (typeof v === 'object') return { kind: 'string' as const, text: JSON.stringify(v) };
		return mdCell(typeof v === 'string' ? v : JSON.stringify(v));
	};
	const header: Cell[] = [{ kind: 'string' as const, text: 'Note' }, ...cols.map((c) => ({ kind: 'string' as const, text: c }))];
	return [header, ...notes.map((n) => [{ kind: 'string' as const, text: n.name }, ...cols.map((c) => toCell(n.props[c]))])];
}
