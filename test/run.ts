import { readFileSync, existsSync } from 'node:fs';
import { join } from 'node:path';
import { zipSync, strToU8 } from 'fflate';
import { DOMParser } from '@xmldom/xmldom';
import { readXlsx, readCsv, readHtmlTable, parseCsv, detectDelimiter, classifyFormat, serialToIso, isoToSerial, colLetters, colIndex, Cell } from '../src/sheet';
import { toMarkdownTable, findTables, planRowNotes, frontmatter, notesToRows, uniqueHeaders, buildBase } from '../src/markdown';
import { alignMarkdownTable, cellsFromGrid, columnStats, duplicateRowIndexes, filterTable, matchLabel, parseGrid, serializeGrid, sortTable, tableToTsv, addGridRow, addGridColumn, setGridCell, pushUndo, popUndo } from '../src/tableOps';
import { writeXlsx, writeCsv, sheetNames } from '../src/xlsxWrite';
import { SheetOpenError } from '../src/zip';
import { LicenseManager, DEFAULT_LICENSE_CONFIG } from '../src/license/licenseManager';
import { EMPTY_LICENSE, HttpPost } from '../src/license/types';
import { checkRegion, CHECKOUT_READY, CHECKOUT_URL } from '../src/license/checkout';
import { PRICE_LABEL, TERMS_URL } from '../src/license/consent';
import { makePolarPost, POLAR_VERSION } from '../src/license/polarHttp';
import { appLocalStore, dataJsonDeviceStore, getDeviceCode, DEVICE_CODE_KEY } from '../src/license/deviceLabel';
import { CROSS_PLUGIN_LINE, multiSheetOfferText, shouldShowProPrompt } from '../src/proNotice';

let passed = 0;
const failures: string[] = [];
const jobs: Promise<void>[] = [];
function test(name: string, fn: () => void | Promise<void>) {
	jobs.push((async () => { try { await fn(); passed++; } catch (e) { failures.push(name + ': ' + (e instanceof Error ? e.message : String(e))); } })());
}
function assert(c: unknown, m: string): asserts c { if (!c) throw new Error(m); }
function eq<T>(a: T, b: T, m = '') { if (a !== b) throw new Error(m + ' expected ' + JSON.stringify(b) + ' got ' + JSON.stringify(a)); }
function has(s: string, sub: string, m = '') { if (!s.includes(sub)) throw new Error((m ? m + ': ' : '') + 'missing ' + JSON.stringify(sub) + ' in\n' + s.slice(0, 1500)); }
function lacks(s: string, sub: string, m = '') { if (s.includes(sub)) throw new Error((m ? m + ': ' : '') + 'unexpected ' + JSON.stringify(sub) + ' in\n' + s.slice(0, 1500)); }
function throwsMsg(fn: () => unknown, re: RegExp, m: string) { try { fn(); } catch (e) { if (e instanceof SheetOpenError && re.test(e.message)) return; throw new Error(m + ': wrong error ' + String(e)); } throw new Error(m + ': no error'); }

const xml = { parse: (s: string) => new DOMParser().parseFromString(s, 'application/xml') as unknown as Document };
const html = (s: string) => new DOMParser().parseFromString(s, 'text/html') as unknown as Document;
const fx = (n: string) => new Uint8Array(readFileSync(join(__dirname, '..', 'test', 'fixtures', n)));
const texts = (rows: Cell[][]) => rows.map((r) => r.map((c) => c.text));
const S = (text: string): Cell => ({ kind: 'string', text });
const N = (num: number): Cell => ({ kind: 'number', num, text: String(num) });

/* ---------- helpers ---------- */
test('column letters', () => { eq(colLetters(0), 'A'); eq(colLetters(25), 'Z'); eq(colLetters(26), 'AA'); eq(colLetters(701), 'ZZ'); eq(colLetters(702), 'AAA'); eq(colIndex('AB'), 27); });
test('dates: serial <-> ISO, 1904 system, times', () => {
	eq(serialToIso(45356), '2024-03-05'); eq(serialToIso(45293.5625), '2024-01-02T13:30'); eq(serialToIso(0, true), '1904-01-01');
	eq(isoToSerial('2024-03-05'), 45356); eq(isoToSerial('2024-01-02T13:30'), 45293.5625); eq(isoToSerial('nope'), null);
});
test('number formats', () => {
	eq(classifyFormat(14, undefined).kind, 'date'); eq(classifyFormat(22, undefined).kind, 'datetime'); eq(classifyFormat(9, undefined).kind, 'percent');
	eq(classifyFormat(164, 'yyyy/mm/dd').kind, 'date'); eq(classifyFormat(165, '[$-409]mmm d, yyyy;@').kind, 'date'); eq(classifyFormat(166, '"Day "0').kind, 'plain');
	eq(classifyFormat(167, '0.00%').decimals, 2); eq(classifyFormat(168, '#,##0.00 [$€-407]').kind, 'plain'); eq(classifyFormat(169, 'h:mm AM/PM').kind, 'time');
	eq(classifyFormat(170, '[h]:mm:ss').kind, 'time'); eq(classifyFormat(171, 'General').kind, 'plain');
});

/* ---------- XLSX reading ---------- */
const lo = existsSync(join(__dirname, '..', 'test', 'fixtures', 'lo', 'openpyxl.xlsx')) ? readXlsx(fx('lo/openpyxl.xlsx'), xml) : null;
test('LibreOffice-saved workbook: sheets, types, dates, percent, links, formulas, line breaks', () => {
	assert(lo, 'fixture missing (run test/fixtures/make.py and the LibreOffice conversion)');
	eq(lo.sheets.map((s) => s.name).join(','), 'Books,Groups', 'empty sheet skipped');
	const b = lo.sheets[0].rows;
	eq(texts(b)[0].join('|'), 'Title|Author|Pages|Read on|Rating|Done|Link');
	eq(b[1][2].kind, 'number'); eq(b[1][2].num, 412);
	eq(b[1][3].kind, 'date'); eq(b[1][3].text, '2024-03-05');
	eq(b[1][4].text, '90%'); eq(b[2][4].text, '50.0%');
	eq(b[1][5].kind, 'bool'); eq(b[1][5].text, 'TRUE');
	eq(b[1][6].link, 'https://example.org/dune'); eq(b[1][6].text, 'site');
	eq(b[2][3].text, '2024-01-02T13:30');
	eq(b[3][0].text, 'Line1\nLine2');
	eq(b[4][2].num, 512, 'cached formula value');
});
test('merged cells are repeated, blank header kept, CJK text', () => {
	assert(lo, 'fixture missing');
	const g = lo.sheets[1].rows;
	eq(texts(g).map((r) => r.join('|')).join('/'), '|Q1|Q2/North|10|20/North|11|21/南部|1.1|2.2');
	const noFill = readXlsx(fx('lo/openpyxl.xlsx'), xml, { fillMerged: false }).sheets[1].rows;
	eq(noFill[2][0].kind, 'empty');
});
test('openpyxl workbook (no cached formula values) reads without crashing', () => {
	const wb = readXlsx(fx('openpyxl.xlsx'), xml);
	eq(wb.sheets[0].rows[1][0].text, 'Dune');
	eq(wb.sheets[0].rows[4][2].kind, 'empty');
});
test('handmade xlsx: inline strings, rich text, phonetic runs, missing r attributes, error cells, 1904 dates', () => {
	const files: Record<string, Uint8Array> = {
		'[Content_Types].xml': strToU8('<Types/>'),
		'xl/workbook.xml': strToU8('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'),
		'xl/_rels/workbook.xml.rels': strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x" Target="/xl/worksheets/s.xml"/></Relationships>'),
		'xl/sharedStrings.xml': strToU8('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>Bold</t></r><r><t xml:space="preserve"> part</t></r></si><si><t>漢字</t><rPh><t>かんじ</t></rPh></si><si><t>a_x000D_b</t></si></sst>'),
		'xl/styles.xml': strToU8('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>'),
		'xl/worksheets/s.xml': strToU8('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="inlineStr"><is><t>inline</t></is></c></row><row><c s="1"><v>0</v></c><c t="e"><v>#DIV/0!</v></c><c t="s"><v>2</v></c></row></sheetData></worksheet>'),
	};
	const wb = readXlsx(zipSync(files), xml);
	eq(texts(wb.sheets[0].rows).map((r) => r.join('|')).join('/'), 'Bold part|漢字|inline/1904-01-01|#DIV/0!|a\rb');
});
test('wrong files get clear messages', () => {
	throwsMsg(() => readXlsx(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0, 0, 0, 0]), xml), /old \.xls/, 'ole');
	throwsMsg(() => readXlsx(strToU8('hello'), xml), /not an \.xlsx/, 'text');
	throwsMsg(() => readXlsx(zipSync({ '[Content_Types].xml': strToU8('<Types/>'), 'word/document.xml': strToU8('<w/>') }), xml), /not an Excel workbook/, 'docx');
	throwsMsg(() => readXlsx(zipSync({ 'a.txt': strToU8('x') }), xml), /not an \.xlsx/, 'zip');
});

/* ---------- CSV ---------- */
test('CSV: quotes, line breaks, BOM, delimiter detection, typing', () => {
	eq(JSON.stringify(parseCsv('a,"b,1","c ""q"""\r\n"x\ny",2,\n', ',')), JSON.stringify([['a', 'b,1', 'c "q"'], ['x\ny', '2', '']]));
	eq(detectDelimiter('a;b;c\n1;2;3\n'), ';'); eq(detectDelimiter('a\tb\n1\t2'), '\t'); eq(detectDelimiter('a,b\n1,2'), ',');
	const wb = readCsv('\uFEFFName,Count,When,Ok\nA,"1,234",2024-05-01,true\nB,007,,FALSE\n', 'list');
	const r = wb.sheets[0].rows;
	eq(r[0][0].text, 'Name'); eq(r[1][1].num, 1234); eq(r[1][2].kind, 'date'); eq(r[1][3].kind, 'bool'); eq(r[2][1].kind, 'string', 'leading zero kept as text'); eq(r[2][2].kind, 'empty');
});

/* ---------- Markdown ---------- */
test('Markdown table: blank header, pipes, line breaks, links, numeric alignment', () => {
	assert(lo, 'fixture missing');
	const t = toMarkdownTable(lo.sheets[0].rows);
	has(t, '| Title | Author | Pages | Read on | Rating | Done | Link |');
	has(t, '| --- | --- | ---: |');
	has(t, '| A \\| B |'); has(t, 'Line1<br>Line2'); has(t, '[site](https://example.org/dune)');
	const g = toMarkdownTable(lo.sheets[1].rows);
	has(g, '| Column 1 | Q1 | Q2 |');
	const nh = toMarkdownTable([[S('x'), S('y')]], { headerRow: false, alignNumbers: true });
	has(nh, '| Column 1 | Column 2 |'); has(nh, '| x | y |');
	eq(toMarkdownTable([]), '');
	eq(uniqueHeaders(['A', 'a', '', 'A']).join(','), 'A,a 2,Column 3,A 3');
});
test('Markdown tables parse back (round trip), tables in code fences are ignored', () => {
	assert(lo, 'fixture missing');
	const md = '# Note\n\n' + toMarkdownTable(lo.sheets[0].rows) + '\n\ntext\n\n~~~\n| a | b |\n| - | - |\n~~~\n\n| k | v |\n|:-|-:|\n| x | 1 |\n';
	const ts = findTables(md);
	eq(ts.length, 2);
	eq(ts[0].start, 2);
	const r = ts[0].rows;
	eq(r[2][0].text, 'A | B'); eq(r[3][0].text, 'Line1\nLine2'); eq(r[1][6].link, 'https://example.org/dune'); eq(r[1][6].text, 'site'); eq(r[1][2].kind, 'number'); eq(r[1][3].kind, 'date');
	eq(ts[1].rows[1][1].num, 1);
});

/* ---------- XLSX writing ---------- */
test('written workbook reads back with types, links and several sheets', () => {
	const rows: Cell[][] = [[S('Name'), S('Count'), S('When'), S('At'), S('Ok'), S('Web')],
		[S('A & <b>'), N(3.5), { kind: 'date', iso: '2024-05-01', text: '2024-05-01' }, { kind: 'date', iso: '2024-05-01T08:15', text: '' }, { kind: 'bool', bool: true, text: 'TRUE' }, { kind: 'string', text: 'site', link: 'https://example.org/?a=1&b=2' }],
		[S('two\nlines'), { kind: 'empty', text: '' }, S(''), S('x'), S('y'), S('z')]];
	const bytes = writeXlsx([{ name: 'Data', rows, header: true }, { name: 'Data', rows: [[S('k')], [N(1)]], header: true }]);
	const wb = readXlsx(bytes, xml);
	eq(wb.sheets.map((s) => s.name).join(','), 'Data,Data 2');
	const r = wb.sheets[0].rows;
	eq(r[1][0].text, 'A & <b>'); eq(r[1][1].num, 3.5); eq(r[1][2].text, '2024-05-01'); eq(r[1][3].text, '2024-05-01T08:15'); eq(r[1][4].text, 'TRUE'); eq(r[1][5].link, 'https://example.org/?a=1&b=2'); eq(r[2][0].text, 'two\nlines');
	eq(sheetNames(['a/b:c', 'x'.repeat(40), 'X'.repeat(40)]).join('|'), 'a b c|' + 'x'.repeat(31) + '|' + 'X'.repeat(29) + ' 2');
	eq(writeCsv([[S('a,b'), S('c')], [S('"q"'), { kind: 'date', iso: '2024-01-01', text: '1/1/24' }]]), '"a,b",c\r\n"""q""",2024-01-01\r\n');
});

/* ---------- one note per row ---------- */
test('row notes: names, duplicates, skipped rows, typed properties, base', () => {
	const rows: Cell[][] = [[S('Title'), S('Pages'), S('Done'), S('Read: on'), S('Tags')],
		[S('Dune'), N(412), { kind: 'bool', bool: true, text: 'TRUE' }, { kind: 'date', iso: '2024-03-05', text: '2024-03-05' }, S('sci-fi, classic')],
		[S('Dune'), N(1), { kind: 'empty', text: '' }, { kind: 'empty', text: '' }, S('')],
		[{ kind: 'empty', text: '' }, N(2), S('x'), S(''), S('')],
		[S('a/b: c?'), N(3), S(''), S(''), S('yes: really')]];
	const p = planRowNotes(rows, { folder: 'Lib/Books', titleColumn: 0, keyColumn: -1, sourceName: 'books' });
	eq(p.notes.map((n) => n.path).join(','), 'Lib/Books/Dune.md,Lib/Books/Dune 2.md,Lib/Books/a b c.md');
	eq(p.skipped, 1);
	const fm = frontmatter(p.notes[0].props);
	eq(fm, '---\nPages: 412\nDone: true\nRead on: 2024-03-05\nTags: "sci-fi, classic"\n---\n');
	eq(frontmatter(p.notes[1].props), '---\nPages: 1\nDone:\nRead on:\nTags:\n---\n');
	has(frontmatter(p.notes[2].props), 'Tags: "yes: really"');
	eq(p.basePath, 'Lib/Books/books.base');
	has(p.base, 'file.inFolder("Lib/Books")'); has(p.base, '      - Pages'); has(p.base, '      - "Read on"');
	has(buildBase('', ['a']), 'file.inFolder("/")');
});
test('folder export rows: note name first, every property, lists joined', () => {
	const r = notesToRows([{ name: 'A', props: { status: 'done', n: 2, tags: ['x', 'y'] } }, { name: 'B', props: { owner: 'me', position: { x: 1 } } }]);
	eq(texts(r).map((x) => x.join('|')).join('/'), 'Note|status|n|tags|owner/A|done|2|x, y|/B||||me');
});

/* ---------- clipboard HTML ---------- */
test('clipboard HTML from Excel/Sheets: links, <br>, colspan/rowspan, blank first cell', () => {
	const t = readHtmlTable(html('<html><body><style>td{}</style><table><tr><td></td><td>Q1</td></tr><tr><td rowspan="2">North</td><td><a href="https://e.org/x">link</a></td></tr><tr><td>a<br>b</td></tr><tr><td colspan="2">wide&nbsp;cell</td></tr></table></body></html>'));
	assert(t, 'no table');
	eq(texts(t).map((r) => r.join('|')).join('/'), '|Q1/North|link/North|a\nb/wide cell|wide cell');
	eq(t[1][1].link, 'https://e.org/x');
	const md = toMarkdownTable(t);
	has(md, '| Column 1 | Q1 |'); has(md, '[link](https://e.org/x)'); has(md, 'a<br>b');
	eq(readHtmlTable(html('<p>no table</p>')), null);
});

/* ---------- license (Pro on sale) ---------- */
test('license: Polar ids baked in, checkout open, region fails closed; empty benefitId locks Pro', async () => {
	eq(CHECKOUT_READY, true); has(CHECKOUT_URL, 'product=sheetwise-pro'); eq(PRICE_LABEL, 'US$9'); has(TERMS_URL, '/sheetwise/terms');
	eq(DEFAULT_LICENSE_CONFIG.productId, '5356043b-2154-4ecf-a160-15d533f8283f'); eq(DEFAULT_LICENSE_CONFIG.benefitId, 'dbc1bdc5-7a1f-471d-90b6-e1367dd58e58'); eq(DEFAULT_LICENSE_CONFIG.organizationId, '189678f8-c892-4af0-8586-0bf2a6873e02');
	let calls = 0;
	const http: HttpPost = async () => { calls++; return { status: 200, json: { status: 'granted', benefit_id: 'x' } }; };
	let saved = { ...EMPTY_LICENSE };
	const lm = new LicenseManager({ ...EMPTY_LICENSE }, { ...DEFAULT_LICENSE_CONFIG, benefitId: '' }, http, () => 1e12, async (c) => { saved = c; });
	await lm.activate('KEY-123', 'test');
	eq(lm.isPro(), false); eq(calls, 0, 'no network when not configured'); has(saved.message, 'not on sale yet');
	eq(await checkRegion(async () => { throw new Error('offline'); }, 50, () => new Promise(() => {})), 'error');
	eq(await checkRegion(async () => ({ status: 200, json: { blocked: true } }), 50, () => new Promise(() => {})), 'blocked');
	eq(await checkRegion(async () => ({ status: 200, json: { blocked: 'no' } }), 50, () => new Promise(() => {})), 'error');
	lacks(JSON.stringify(DEFAULT_LICENSE_CONFIG), 'binderwise');
});

test('every Polar request carries Polar-Version: 2026-10', async () => {
	eq(POLAR_VERSION, '2026-10');
	const seen: Array<{ url: string; headers: Record<string, string>; body: string }> = [];
	const post = makePolarPost(async (req) => { seen.push(req); return { status: 200, json: { id: 'a', status: 'granted', benefit_id: 'b' } }; });
	const cfg = { ...DEFAULT_LICENSE_CONFIG, benefitId: '00000000-0000-4000-8000-000000000001', productId: '00000000-0000-4000-8000-000000000002' };
	const lm = new LicenseManager({ ...EMPTY_LICENSE }, cfg, post, () => 1e12, async () => {});
	await lm.activate('KEY-1', 'dev');
	await lm.clear();
	assert(seen.length >= 2, 'requests made: ' + seen.length);
	for (const s2 of seen) { has(s2.url, 'api.polar.sh'); eq(s2.headers['Polar-Version'], '2026-10', s2.url); }
	assert(seen.some((s2) => s2.url.includes('/activate')) && seen.some((s2) => s2.url.includes('/validate')), 'activate + validate sent: ' + seen.map((x) => x.url).join(' '));
});

test('device code: app.loadLocalStorage when available; data.json fallback otherwise; never window.localStorage', () => {
	const mem = new Map<string, unknown>();
	const app = { loadLocalStorage: (k: string) => mem.get(k) ?? null, saveLocalStorage: (k: string, v: string) => { mem.set(k, v); } };
	const st = appLocalStore(app);
	assert(st, 'app store');
	const c1 = getDeviceCode(st, () => 0.5);
	eq(mem.get(DEVICE_CODE_KEY), c1); eq(getDeviceCode(st), c1, 'stable');
	eq(appLocalStore({}), null, 'old Obsidian -> null');
	const settings: { deviceCode?: string } = {};
	const fb = dataJsonDeviceStore(settings);
	const c2 = getDeviceCode(fb, () => 0.25);
	eq(settings.deviceCode, c2, 'stored in settings'); eq(fb.needsSave, true, 'needs save');
	const fb2 = dataJsonDeviceStore(settings);
	eq(getDeviceCode(fb2), c2, 'reloaded from data.json'); assert(!fb2.needsSave, 'no rewrite');
	settings.deviceCode = 'BAD!';
	const c3 = getDeviceCode(dataJsonDeviceStore(settings), () => 0.75);
	assert(/^[0-9a-z]{4}$/.test(c3) && settings.deviceCode === c3, 'invalid code replaced');
});

/* ---------- table view helpers ---------- */
test('table search: match count, case-insensitive, links, empty query keeps every row', () => {
	const rows: Cell[][] = [[S('Title'), S('Link')], [S('Dune'), { kind: 'string', text: 'site', link: 'https://example.org/dune' }], [S('Hyperion'), S('other')]];
	eq(filterTable(rows, '', true).matchCount, 2);
	eq(filterTable(rows, 'DUNE', true).matchCount, 1);
	eq(filterTable(rows, 'example.org', true).body[0][0].text, 'Dune');
	eq(filterTable(rows, 'zzz', true).matchCount, 0);
	eq(matchLabel(1, 2, 'dune'), '1 of 2 rows');
	eq(matchLabel(2, 2, ''), '2 rows');
});
test('column stats: filled, unique, and sum/avg/min/max only for numeric columns', () => {
	const rows: Cell[][] = [[S('Name'), S('Pages'), S('Note')], [S('A'), N(10), S('x')], [S('B'), N(30), S('')], [S('A'), { kind: 'empty', text: '' }, S('y')]];
	const st = columnStats(rows, true);
	eq(st[0].filled, 3); eq(st[0].unique, 2); eq(st[0].numeric, false);
	eq(st[1].numeric, true); eq(st[1].sum, 40); eq(st[1].avg, 20); eq(st[1].min, 10); eq(st[1].max, 30); eq(st[1].filled, 2);
	eq(st[2].numeric, false); eq(st[2].filled, 2);
});
test('sort keeps the header, orders numbers, and sinks empty cells', () => {
	const rows: Cell[][] = [[S('N')], [N(3)], [{ kind: 'empty', text: '' }], [N(1)], [N(2)]];
	eq(sortTable(rows, 0, 'asc', true).slice(1).map((r) => r[0].text).join(','), '1,2,3,');
	eq(sortTable(rows, 0, 'desc', true).slice(1).map((r) => r[0].text).join(','), '3,2,1,');
});
test('duplicate rows are all marked; header is ignored', () => {
	const rows: Cell[][] = [[S('A')], [S('x')], [S('y')], [S('x')]];
	const d = duplicateRowIndexes(rows, true);
	assert(d.has(1) && d.has(3) && !d.has(0) && !d.has(2), 'dups ' + [...d].join(','));
});
test('CSV grid round trip, TSV, add row/column, undo stack', () => {
	const parsed = parseGrid('Name,Note\nA,"x, y"\n', ',');
	eq(parsed.grid[1][1], 'x, y');
	const back = parseGrid(serializeGrid(parsed.grid, ','), ',');
	eq(back.grid[1][1], 'x, y');
	eq(parseGrid('a\tb\n1\t2\n', '\t').delimiter, '\t');
	eq(cellsFromGrid([['n'], ['3']])[1][0].kind, 'number');
	eq(addGridRow([['a']]).length, 2);
	eq(addGridColumn([['a', 'b']])[0].length, 3);
	eq(setGridCell([['a']], 0, 0, 'z')[0][0], 'z');
	const u = popUndo(pushUndo([], [['a']]));
	eq(u.grid?.[0][0], 'a');
	eq(tableToTsv([[S('a b'), S('c')]]), 'a b\tc');
});
test('align Markdown table pads columns and keeps numeric delimiter', () => {
	const aligned = alignMarkdownTable('| a | b |\n| --- | ---: |\n| long | 1 |');
	has(aligned, '| long |    1 |');
	has(aligned, '| a    |    b |');
	has(aligned, '---:');
});

test('Pro notice gate: free, once per session, dismissed, never for Pro', () => {
	eq(shouldShowProPrompt({ isPro: false, dismissed: false, shownThisSession: false }), true);
	eq(shouldShowProPrompt({ isPro: true, dismissed: false, shownThisSession: false }), false);
	eq(shouldShowProPrompt({ isPro: false, dismissed: true, shownThisSession: false }), false);
	eq(shouldShowProPrompt({ isPro: false, dismissed: false, shownThisSession: true }), false);
	eq(multiSheetOfferText(1), null);
	eq(multiSheetOfferText(2), 'This workbook has 2 sheets; Sheetwise Pro imports all of them at once.');
	has(CROSS_PLUGIN_LINE, 'Importwise');
	has(CROSS_PLUGIN_LINE, 'Binderwise');
	has(CROSS_PLUGIN_LINE, 'Passagewise');
});

void Promise.all(jobs).then(() => {
	for (const f of failures) console.error('FAIL ' + f);
	console.log(passed + ' passed, ' + failures.length + ' failed');
	if (failures.length) process.exit(1);
});
