/**
 * Spreadsheet model plus readers for .xlsx/.xlsm (OOXML) and CSV/TSV. Pure: no obsidian import,
 * so everything here is unit-tested in Node. XML goes through an injected parser (DOMParser in Obsidian).
 */
import { attr, child, descendants, kids, local, XmlParser } from './xml';
import { decodeUtf8, openZip, SheetOpenError } from './zip';

export type CellKind = 'empty' | 'string' | 'number' | 'bool' | 'date' | 'error';
export interface Cell {
	kind: CellKind;
	/** What the cell shows, ready for Markdown (dates as ISO, percentages with %). */
	text: string;
	num?: number;
	bool?: boolean;
	/** ISO date or date-time for kind 'date'. */
	iso?: string;
	link?: string;
}
export interface Sheet { name: string; rows: Cell[][]; }
export interface Workbook { sheets: Sheet[]; warnings: string[]; }

export const EMPTY: Cell = { kind: 'empty', text: '' };
export const MAX_CELLS = 250_000;

/* ---------------- helpers ---------------- */

export function colIndex(letters: string): number {
	let n = 0;
	for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
	return n - 1;
}
export function colLetters(i: number): string {
	let s = '';
	for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
	return s;
}
export function parseRef(ref: string): { r: number; c: number } | null {
	const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim());
	return m ? { r: parseInt(m[2], 10) - 1, c: colIndex(m[1]) } : null;
}

/** Rounds floating noise (0.1+0.2) the way Excel shows it: 15 significant digits. */
export function cleanNumber(v: number): string {
	if (!isFinite(v)) return String(v);
	const s = String(Number(v.toPrecision(15)));
	return s.includes('e') ? v.toString() : s;
}

const pad = (n: number, w = 2) => String(n).padStart(w, '0');
/** Excel serial date to ISO (yyyy-mm-dd, plus THH:mm[:ss] when there is a time part). */
export function serialToIso(serial: number, date1904 = false, withTime: boolean | 'auto' = 'auto'): string {
	const ms = Math.round((serial + (date1904 ? 1462 : 0)) * 86400000);
	const d = new Date(Date.UTC(1899, 11, 30) + ms);
	const day = d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
	const frac = ms % 86400000;
	const time = withTime === true || (withTime === 'auto' && frac !== 0);
	if (!time) return day;
	const t = pad(d.getUTCHours()) + ':' + pad(d.getUTCMinutes());
	return day + 'T' + t + (d.getUTCSeconds() ? ':' + pad(d.getUTCSeconds()) : '');
}
export function isoToSerial(iso: string): number | null {
	const m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/.exec(iso.trim());
	if (!m) return null;
	const t = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0));
	if (isNaN(t)) return null;
	return (t - Date.UTC(1899, 11, 30)) / 86400000;
}

const BUILTIN_DATE = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);
const BUILTIN_TIME_ONLY = new Set([18, 19, 20, 21, 45, 46, 47]);
const BUILTIN_PERCENT = new Map([[9, 0], [10, 2]]);

export interface NumFmt { kind: 'date' | 'datetime' | 'time' | 'percent' | 'plain'; decimals: number; }
export function classifyFormat(id: number, code: string | undefined): NumFmt {
	if (BUILTIN_PERCENT.has(id)) return { kind: 'percent', decimals: BUILTIN_PERCENT.get(id)! };
	if (BUILTIN_DATE.has(id)) return { kind: BUILTIN_TIME_ONLY.has(id) ? 'time' : id === 22 ? 'datetime' : 'date', decimals: 0 };
	if (!code) return { kind: 'plain', decimals: 0 };
	const bare = code.split(';')[0].replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[(?!h\]|m\]|s\])[^\]]*\]/gi, '');
	if (/%/.test(bare)) { const m = /\.(0+)/.exec(bare); return { kind: 'percent', decimals: m ? m[1].length : 0 }; }
	if (/General/i.test(bare)) return { kind: 'plain', decimals: 0 };
	const hasDate = /[dy]/i.test(bare) || /(^|[^h:])m{3,}/i.test(bare);
	const hasTime = /[hs]/i.test(bare) || /AM\/PM/i.test(bare);
	if (hasDate && hasTime) return { kind: 'datetime', decimals: 0 };
	if (hasDate) return { kind: 'date', decimals: 0 };
	if (hasTime) return { kind: 'time', decimals: 0 };
	if (/(^|[^0#])m+([^0#]|$)/i.test(bare) && !/[0#]/.test(bare)) return { kind: 'date', decimals: 0 };
	return { kind: 'plain', decimals: 0 };
}

function numberCell(v: number, fmt: NumFmt, date1904: boolean): Cell {
	if (fmt.kind === 'percent') return { kind: 'number', num: v, text: (Number((v * 100).toFixed(fmt.decimals))).toFixed(fmt.decimals) + '%' };
	if (fmt.kind === 'date' || fmt.kind === 'datetime') {
		const iso = serialToIso(v, date1904, fmt.kind === 'datetime' ? true : 'auto');
		return { kind: 'date', num: v, iso, text: iso };
	}
	if (fmt.kind === 'time') {
		const iso = serialToIso(v, date1904, true);
		return { kind: 'date', num: v, iso, text: v < 1 ? iso.slice(11) : iso };
	}
	return { kind: 'number', num: v, text: cleanNumber(v) };
}

/* ---------------- XLSX ---------------- */

function resolvePath(fromDir: string, target: string): string {
	if (target.startsWith('/')) return target.slice(1);
	const parts = (fromDir ? fromDir.split('/') : []).concat(target.split('/'));
	const out: string[] = [];
	for (const p of parts) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); }
	return out.join('/');
}

function rels(files: Record<string, Uint8Array>, xml: XmlParser, path: string): Map<string, { target: string; external: boolean }> {
	const map = new Map<string, { target: string; external: boolean }>();
	const bytes = files[path];
	if (!bytes) return map;
	const doc = xml.parse(decodeUtf8(bytes));
	for (const r of descendants(doc.documentElement, 'Relationship')) {
		const id = attr(r, 'Id'); const target = attr(r, 'Target');
		if (id && target) map.set(id, { target, external: (attr(r, 'TargetMode') ?? '').toLowerCase() === 'external' });
	}
	return map;
}

/** Text of a shared-string item or inline string, without phonetic (rPh) runs. */
function richText(si: Element): string {
	let s = '';
	const walk = (e: Element) => {
		for (const k of kids(e)) {
			const n = local(k);
			if (n === 'rPh' || n === 'phoneticPr') continue;
			if (n === 't') s += k.textContent ?? '';
			else walk(k);
		}
	};
	walk(si);
	return s.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16)));
}

export interface ReadOptions { fillMerged: boolean; }

export function readXlsx(bytes: Uint8Array, xml: XmlParser, opts: ReadOptions = { fillMerged: true }): Workbook {
	const files = openZip(bytes, (n) => n === 'xl/workbook.xml' || n === 'xl/_rels/workbook.xml.rels' || n === 'xl/sharedStrings.xml' || n === 'xl/styles.xml'
		|| /^xl\/worksheets\/[^/]+\.xml$/.test(n) || /^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(n) || n === '[Content_Types].xml');
	if (!files['xl/workbook.xml']) {
		if (files['[Content_Types].xml']) throw new SheetOpenError('This is an Office file but not an Excel workbook.');
		throw new SheetOpenError('This file is not an .xlsx workbook.');
	}
	const warnings: string[] = [];
	const wb = xml.parse(decodeUtf8(files['xl/workbook.xml'])).documentElement;
	const date1904 = /^(1|true)$/i.test(attr(child(wb, 'workbookPr'), 'date1904') ?? '');
	const wbRels = rels(files, xml, 'xl/_rels/workbook.xml.rels');

	const shared: string[] = [];
	if (files['xl/sharedStrings.xml']) {
		for (const si of kids(xml.parse(decodeUtf8(files['xl/sharedStrings.xml'])).documentElement)) if (local(si) === 'si') shared.push(richText(si));
	}
	const fmts: NumFmt[] = [];
	if (files['xl/styles.xml']) {
		const st = xml.parse(decodeUtf8(files['xl/styles.xml'])).documentElement;
		const custom = new Map<number, string>();
		for (const f of descendants(st, 'numFmt')) custom.set(parseInt(attr(f, 'numFmtId') ?? '-1', 10), attr(f, 'formatCode') ?? '');
		const xfs = child(st, 'cellXfs');
		if (xfs) for (const xf of kids(xfs)) {
			const id = parseInt(attr(xf, 'numFmtId') ?? '0', 10);
			fmts.push(classifyFormat(id, custom.get(id)));
		}
	}

	const sheets: Sheet[] = [];
	let cells = 0;
	const sheetsEl = child(wb, 'sheets');
	for (const s of sheetsEl ? kids(sheetsEl) : []) {
		if (local(s) !== 'sheet') continue;
		const name = attr(s, 'name') ?? 'Sheet' + (sheets.length + 1);
		const rel = wbRels.get(attr(s, 'id', 'r') ?? '');
		if (!rel) continue;
		const path = resolvePath('xl', rel.target);
		const data = files[path];
		if (!data) { warnings.push('Sheet “' + name + '” is a chart or dialog sheet and was skipped.'); continue; }
		const ws = xml.parse(decodeUtf8(data)).documentElement;
		const dir = path.slice(0, path.lastIndexOf('/'));
		const sRels = rels(files, xml, dir + '/_rels/' + path.slice(path.lastIndexOf('/') + 1) + '.rels');
		const rows: Cell[][] = [];
		const sd = child(ws, 'sheetData');
		let rIdx = -1;
		for (const row of sd ? kids(sd) : []) {
			if (local(row) !== 'row') continue;
			const rAttr = attr(row, 'r');
			rIdx = rAttr ? parseInt(rAttr, 10) - 1 : rIdx + 1;
			let cIdx = -1;
			for (const c of kids(row)) {
				if (local(c) !== 'c') continue;
				const ref = parseRef(attr(c, 'r') ?? '');
				cIdx = ref ? ref.c : cIdx + 1;
				const t = attr(c, 't') ?? 'n';
				const v = child(c, 'v')?.textContent ?? '';
				let cell: Cell = EMPTY;
				if (t === 's') { const str = shared[parseInt(v, 10)] ?? ''; cell = str ? { kind: 'string', text: str } : EMPTY; }
				else if (t === 'inlineStr') { const is = child(c, 'is'); const str = is ? richText(is) : ''; cell = str ? { kind: 'string', text: str } : EMPTY; }
				else if (t === 'str') cell = v ? { kind: 'string', text: v } : EMPTY;
				else if (t === 'b') cell = v === '' ? EMPTY : { kind: 'bool', bool: v === '1', text: v === '1' ? 'TRUE' : 'FALSE' };
				else if (t === 'e') cell = { kind: 'error', text: v || '#ERROR' };
				else if (t === 'd') cell = v ? { kind: 'date', iso: v.replace(/Z$/, '').replace(/T00:00(:00)?(\.0+)?$/, ''), text: v.replace(/Z$/, '').replace(/T00:00(:00)?(\.0+)?$/, '') } : EMPTY;
				else if (v !== '') {
					const num = Number(v);
					const fmt = fmts[parseInt(attr(c, 's') ?? '0', 10)] ?? { kind: 'plain', decimals: 0 };
					cell = isNaN(num) ? { kind: 'string', text: v } : numberCell(num, fmt, date1904);
				}
				if (cell.kind === 'empty') continue;
				if (++cells > MAX_CELLS) throw new SheetOpenError('This workbook has more than ' + MAX_CELLS.toLocaleString('en-US') + ' filled cells. Split it into smaller files first.');
				(rows[rIdx] ??= [])[cIdx] = cell;
			}
		}
		// Hyperlinks
		for (const h of descendants(ws, 'hyperlink')) {
			const ref = (attr(h, 'ref') ?? '').split(':')[0];
			const p = parseRef(ref);
			if (!p) continue;
			const rid = attr(h, 'id', 'r');
			const target = rid ? sRels.get(rid) : undefined;
			const url = target?.external ? target.target : null;
			if (!url || !/^(https?:|mailto:)/i.test(url)) continue;
			const row = (rows[p.r] ??= []);
			const cur = row[p.c] ?? { kind: 'string', text: attr(h, 'display') ?? url };
			row[p.c] = { ...cur, kind: cur.kind === 'empty' ? 'string' : cur.kind, text: cur.text || url, link: url };
		}
		// Merged cells: copy the top-left value into the rest of the range.
		if (opts.fillMerged) for (const m of descendants(ws, 'mergeCell')) {
			const [a, b] = (attr(m, 'ref') ?? '').split(':');
			const p = parseRef(a ?? ''); const q = parseRef(b ?? '');
			if (!p || !q) continue;
			const src = rows[p.r]?.[p.c];
			if (!src) continue;
			if ((q.r - p.r + 1) * (q.c - p.c + 1) > 10000) continue;
			for (let r = p.r; r <= q.r; r++) for (let c = p.c; c <= q.c; c++) if (r !== p.r || c !== p.c) (rows[r] ??= [])[c] = src;
		}
		const dense = densify(rows);
		if (dense.length) sheets.push({ name, rows: dense });
	}
	if (!sheets.length) throw new SheetOpenError('No worksheets with data were found in this workbook.');
	return { sheets, warnings };
}

/** Fills holes with EMPTY and trims empty trailing rows and columns. */
export function densify(rows: Cell[][]): Cell[][] {
	let width = 0;
	let height = 0;
	for (let r = 0; r < rows.length; r++) {
		const row = rows[r];
		if (!row) continue;
		for (let c = 0; c < row.length; c++) if (row[c] && row[c].kind !== 'empty') { width = Math.max(width, c + 1); height = r + 1; }
	}
	const out: Cell[][] = [];
	for (let r = 0; r < height; r++) {
		const row = rows[r] ?? [];
		const o: Cell[] = [];
		for (let c = 0; c < width; c++) o.push(row[c] ?? EMPTY);
		out.push(o);
	}
	return out;
}

/** Drops rows and columns that are completely empty (leading blank rows above a table are common). */
export function trimBlank(rows: Cell[][]): Cell[][] {
	const keepRow = rows.filter((r) => r.some((c) => c.kind !== 'empty'));
	if (!keepRow.length) return [];
	const width = Math.max(...keepRow.map((r) => r.length));
	const keepCol: number[] = [];
	for (let c = 0; c < width; c++) if (keepRow.some((r) => r[c] && r[c].kind !== 'empty')) keepCol.push(c);
	return keepRow.map((r) => keepCol.map((c) => r[c] ?? EMPTY));
}

/* ---------------- CSV / TSV ---------------- */

export function detectDelimiter(text: string): string {
	const sample = text.slice(0, 20000).split(/\r?\n/).slice(0, 20);
	let best = ',';
	let bestScore = -1;
	for (const d of [',', ';', '\t', '|']) {
		const counts = sample.filter((l) => l.length).map((l) => splitCsvLine(l, d).length);
		if (!counts.length) continue;
		const first = counts[0];
		const same = counts.filter((n) => n === first).length;
		const score = first > 1 ? same * first : 0;
		if (score > bestScore) { best = d; bestScore = score; }
	}
	return best;
}
function splitCsvLine(line: string, d: string): string[] { return parseCsv(line, d)[0] ?? []; }

/** RFC 4180 parser: quoted fields, doubled quotes, delimiters and line breaks inside quotes. */
export function parseCsv(text: string, delimiter: string): string[][] {
	const rows: string[][] = [];
	let row: string[] = [];
	let field = '';
	let i = 0;
	let quoted = false;
	const s = text.replace(/^\uFEFF/, '');
	while (i < s.length) {
		const ch = s[i];
		if (quoted) {
			if (ch === '"') { if (s[i + 1] === '"') { field += '"'; i += 2; continue; } quoted = false; i++; continue; }
			field += ch; i++; continue;
		}
		if (ch === '"' && field === '') { quoted = true; i++; continue; }
		if (ch === delimiter) { row.push(field); field = ''; i++; continue; }
		if (ch === '\r' || ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; i += ch === '\r' && s[i + 1] === '\n' ? 2 : 1; continue; }
		field += ch; i++;
	}
	if (field !== '' || row.length) { row.push(field); rows.push(row); }
	return rows;
}

/** Turns CSV text into typed cells: numbers, TRUE/FALSE and ISO dates are recognised; everything else is text. */
export function typeText(v: string): Cell {
	const t = v;
	if (t.trim() === '') return EMPTY;
	if (/^-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(t.trim()) && !/^0\d/.test(t.trim())) {
		const n = Number(t.trim().replace(/,/g, ''));
		if (isFinite(n)) return { kind: 'number', num: n, text: t.trim() };
	}
	if (/^(true|false)$/i.test(t.trim())) { const b = /^true$/i.test(t.trim()); return { kind: 'bool', bool: b, text: b ? 'TRUE' : 'FALSE' }; }
	if (/^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2})?)?$/.test(t.trim()) && isoToSerial(t) !== null) return { kind: 'date', iso: t.trim().replace(' ', 'T'), text: t.trim() };
	return { kind: 'string', text: t };
}

export function readCsv(text: string, name: string, delimiter?: string): Workbook {
	const d = delimiter ?? detectDelimiter(text);
	const raw = parseCsv(text, d);
	if (raw.reduce((a, r) => a + r.length, 0) > MAX_CELLS) throw new SheetOpenError('This file has more than ' + MAX_CELLS.toLocaleString('en-US') + ' cells. Split it into smaller files first.');
	const rows = densify(raw.map((r) => r.map(typeText)));
	if (!rows.length) throw new SheetOpenError('This file is empty.');
	return { sheets: [{ name, rows }], warnings: [] };
}

/* ---------------- Clipboard HTML (Excel, Google Sheets, Numbers, LibreOffice) ---------------- */

/** Reads the first <table> of clipboard HTML. Keeps links; colspan/rowspan values are repeated. */
export function readHtmlTable(doc: Document): Cell[][] | null {
	const table = doc.getElementsByTagName('table')[0];
	if (!table) return null;
	const grid: Cell[][] = [];
	const trs = Array.from(table.getElementsByTagName('tr'));
	trs.forEach((tr, r) => {
		let c = 0;
		for (const node of Array.from(tr.childNodes)) {
			if (node.nodeType !== 1) continue;
			const td = node as Element;
			const tag = td.tagName.toLowerCase();
			if (tag !== 'td' && tag !== 'th') continue;
			while (grid[r]?.[c]) c++;
			const a = td.getElementsByTagName('a')[0];
			const href = a?.getAttribute('href') ?? '';
			const brText = htmlCellText(td);
			let cell = typeText(brText);
			if (href && /^(https?:|mailto:)/i.test(href)) cell = { ...(cell.kind === 'empty' ? { kind: 'string' as const, text: href } : cell), link: href };
			const cs = Math.min(50, Math.max(1, parseInt(td.getAttribute('colspan') ?? '1', 10) || 1));
			const rs = Math.min(500, Math.max(1, parseInt(td.getAttribute('rowspan') ?? '1', 10) || 1));
			for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) (grid[r + i] ??= [])[c + j] = cell;
			c += cs;
		}
	});
	return densify(grid);
}

function htmlCellText(el: Element): string {
	let s = '';
	const walk = (n: Node) => {
		if (n.nodeType === 3) { s += (n.nodeValue ?? '').replace(/\s+/g, ' '); return; }
		if (n.nodeType !== 1) return;
		const tag = (n as Element).tagName.toLowerCase();
		if (tag === 'style' || tag === 'script') return;
		if (tag === 'br') { s += '\n'; return; }
		const block = tag === 'p' || tag === 'div';
		if (block && s && !s.endsWith('\n')) s += '\n';
		for (let k = n.firstChild; k; k = k.nextSibling) walk(k);
	};
	walk(el);
	return s.replace(/\u00a0/g, ' ').replace(/ *\n */g, '\n').trim();
}
