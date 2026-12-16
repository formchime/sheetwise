/**
 * Minimal, standards-conforming .xlsx writer (SpreadsheetML strict subset): typed cells, dates with a date format,
 * bold frozen header row with a filter, clickable hyperlinks, column widths. Pure: no obsidian import.
 */
import { strToU8, zipSync } from 'fflate';
import { Cell, colLetters, isoToSerial } from './sheet';

export interface OutSheet { name: string; rows: Cell[][]; header: boolean; }

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
	.split('').filter((ch) => { const n = ch.charCodeAt(0); return n >= 32 || n === 9 || n === 10 || n === 13; }).join('');

export function sheetNames(names: string[]): string[] {
	const used = new Set<string>();
	return names.map((n, i) => {
		let base = n.replace(/[[\]:*?/\\]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || 'Sheet' + (i + 1);
		let name = base;
		for (let k = 2; used.has(name.toLowerCase()); k++) { const suf = ' ' + k; name = base.slice(0, 31 - suf.length) + suf; }
		used.add(name.toLowerCase());
		base = name;
		return base;
	});
}

export function writeXlsx(sheets: OutSheet[]): Uint8Array {
	const names = sheetNames(sheets.map((s) => s.name));
	const files: Record<string, Uint8Array> = {};
	const ct: string[] = [];
	const wbRels: string[] = [];
	const wbSheets: string[] = [];
	sheets.forEach((s, i) => {
		const n = i + 1;
		const { xml, links } = sheetXml(s);
		files['xl/worksheets/sheet' + n + '.xml'] = strToU8(xml);
		if (links.length) files['xl/worksheets/_rels/sheet' + n + '.xml.rels'] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
			+ links.map((u, k) => '<Relationship Id="rIdL' + (k + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + esc(u) + '" TargetMode="External"/>').join('') + '</Relationships>');
		ct.push('<Override PartName="/xl/worksheets/sheet' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
		wbRels.push('<Relationship Id="rId' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + n + '.xml"/>');
		wbSheets.push('<sheet name="' + esc(names[i]) + '" sheetId="' + n + '" r:id="rId' + n + '"/>');
	});
	const stylesId = sheets.length + 1;
	files['[Content_Types].xml'] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + ct.join('') + '</Types>');
	files['_rels/.rels'] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
	files['xl/workbook.xml'] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + wbSheets.join('') + '</sheets></workbook>');
	files['xl/_rels/workbook.xml.rels'] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + wbRels.join('') + '<Relationship Id="rId' + stylesId + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
	// Styles: 0 default, 1 date, 2 date-time, 3 bold header, 4 hyperlink (blue underline)
	files['xl/styles.xml'] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd hh:mm"/></numFmts><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
	return zipSync(files, { level: 6 });
}

function sheetXml(s: OutSheet): { xml: string; links: string[] } {
	const width = Math.max(1, ...s.rows.map((r) => r.length));
	const widths: number[] = new Array<number>(width).fill(8);
	const links: string[] = [];
	const hl: string[] = [];
	const rowsXml = s.rows.map((r, ri) => {
		const cells = r.map((c, ci) => {
			const ref = colLetters(ci) + (ri + 1);
			const head = s.header && ri === 0;
			widths[ci] = Math.min(60, Math.max(widths[ci], ...c.text.split('\n').map((l) => l.length + 2)));
			if (c.kind === 'empty') return '';
			if (c.link) { links.push(c.link); hl.push('<hyperlink ref="' + ref + '" r:id="rIdL' + links.length + '"/>'); }
			const style = head ? ' s="3"' : c.link ? ' s="4"' : '';
			if (!head && c.kind === 'number' && c.num !== undefined && isFinite(c.num)) return '<c r="' + ref + '"' + style + '><v>' + c.num + '</v></c>';
			if (!head && c.kind === 'bool') return '<c r="' + ref + '" t="b"' + style + '><v>' + (c.bool ? 1 : 0) + '</v></c>';
			if (!head && c.kind === 'date' && c.iso) {
				const serial = isoToSerial(c.iso);
				if (serial !== null) return '<c r="' + ref + '" s="' + (c.iso.includes('T') ? 2 : 1) + '"><v>' + serial + '</v></c>';
			}
			return '<c r="' + ref + '" t="inlineStr"' + style + '><is><t xml:space="preserve">' + esc(c.text) + '</t></is></c>';
		}).join('');
		return '<row r="' + (ri + 1) + '">' + cells + '</row>';
	}).join('');
	const lastRef = colLetters(width - 1) + Math.max(1, s.rows.length);
	const view = s.header && s.rows.length > 1 ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
	const cols = '<cols>' + widths.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols>';
	const filter = s.header && s.rows.length > 1 ? '<autoFilter ref="A1:' + lastRef + '"/>' : '';
	const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:' + lastRef + '"/>'
		+ view + cols + '<sheetData>' + rowsXml + '</sheetData>' + filter + (hl.length ? '<hyperlinks>' + hl.join('') + '</hyperlinks>' : '') + '</worksheet>';
	return { xml, links };
}

/** CSV with CRLF line ends, quoting only when needed; dates as ISO. */
export function writeCsv(rows: Cell[][], delimiter = ','): string {
	const q = (s: string) => (s.includes(delimiter) || /["\r\n]/.test(s) || /^\s|\s$/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s);
	return rows.map((r) => r.map((c) => q(c.kind === 'date' && c.iso ? c.iso : c.text)).join(delimiter)).join('\r\n') + '\r\n';
}
