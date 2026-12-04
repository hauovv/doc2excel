/** Minimal editable OOXML writer for buildLayout results. No filesystem or SQL access. */
import { createHash } from 'node:crypto';
import { deflateRawSync } from 'node:zlib';
import type { LayoutResult } from './types.ts';

export interface XlsxOptions { sheetName?: string }

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAX_CELLS = 2_000_000;
const settingsOrder = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'mergeCells', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks'];
const settingTags = new Set(['sheetPr', 'tabColor', 'outlinePr', 'pageSetUpPr', 'dimension', 'sheetViews', 'sheetView', 'pane', 'selection', 'sheetFormatPr', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter', 'rowBreaks', 'colBreaks', 'brk']);
const styleTags = new Set(['styleSheet', 'numFmts', 'numFmt', 'fonts', 'font', 'name', 'charset', 'family', 'b', 'i', 'strike', 'outline', 'shadow', 'condense', 'extend', 'color', 'sz', 'u', 'vertAlign', 'scheme', 'fills', 'fill', 'patternFill', 'fgColor', 'bgColor', 'borders', 'border', 'left', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal', 'start', 'end', 'cellStyleXfs', 'cellXfs', 'xf', 'alignment', 'protection', 'cellStyles', 'cellStyle', 'dxfs', 'dxf', 'tableStyles', 'tableStyle', 'tableStyleElement', 'colors', 'indexedColors', 'rgbColor', 'mruColors']);
const xml = (value: unknown): string => String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
function fail(message: string): never { throw new Error(`doc2excel: ${message}`); }
function integer(value: number, min: number, max: number, label: string): number {
  if (!Number.isInteger(value) || value < min || value > max) fail(`Invalid ${label}.`);
  return value;
}
function columnName(value: number): string {
  let result = '';
  for (let n = value; n; n = Math.floor((n - 1) / 26)) result = String.fromCharCode(65 + (n - 1) % 26) + result;
  return result;
}
type Rect = { row: number; col: number; lastRow: number; lastCol: number; ref: string };
function range(ref: string): Rect {
  const match = /^([A-Z]{1,3})([1-9][0-9]*)(?::([A-Z]{1,3})([1-9][0-9]*))?$/.exec(ref);
  if (!match) fail('Invalid cell range: ' + ref);
  const col = (s: string): number => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const row = integer(Number(match[2]), 1, 1048576, 'row');
  const firstCol = integer(col(match[1]!), 1, 16384, 'column');
  const lastRow = integer(Number(match[4] ?? match[2]), row, 1048576, 'last row');
  const lastCol = integer(col(match[3] ?? match[1]!), firstCol, 16384, 'last column');
  return { row, col: firstCol, lastRow, lastCol, ref };
}
function hasUnpairedSurrogate(value: string): boolean {
  for (let i = 0; i < value.length; i++) {
    const c = value.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdbff) {
      const next = value.charCodeAt(++i);
      if (!(next >= 0xdc00 && next <= 0xdfff)) return true;
    } else if (c >= 0xdc00 && c <= 0xdfff) return true;
  }
  return false;
}
function spreadsheetText(value: string): string {
  if (value.length > 32767 || hasUnpairedSurrogate(value)) fail('Text exceeds Excel limits or contains an unpaired surrogate.');
  return xml(value.replace(/_x[0-9a-f]{4}_/gi, m => '_x005F_' + m.slice(1)).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, c => '_x' + c.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase() + '_'));
}

/** This is a guard for our generated XML subset, not an arbitrary OOXML importer. */
function generatedXml(value: string, root: string, allowed: ReadonlySet<string>): string {
  if (typeof value !== 'string' || value.length > 8 * 1024 * 1024) fail('Invalid XML metadata size.');
  const text = value.replace(/^<\?xml\s+version="1\.0"(?:\s+encoding="UTF-8")?(?:\s+standalone="yes")?\s*\?>/i, '');
  if (/<!|<\?|\b(?:r:|TargetMode|schemaLocation|href\s*=|src\s*=)/i.test(text) || /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(text) || hasUnpairedSurrogate(text)) fail('Unsafe XML metadata.');
  if (/&(?!(?:amp|lt|gt|quot|apos);)/.test(text)) fail('Unsupported XML entity.');
  const stack: string[] = []; let roots = 0; let previous = 0;
  const tags = /<\/?([A-Za-z_][\w:.-]*)(?:\s+[^<>]*)?\s*\/?>/g;
  for (const match of text.matchAll(tags)) {
    const between = text.slice(previous, match.index);
    if (between.includes('<') || between.includes('>') || (!stack.length && between.trim())) fail('Malformed XML metadata.');
    const token = match[0], tag = match[1]!;
    if (!allowed.has(tag)) fail('Unsupported XML tag: ' + tag);
    if (token.startsWith('</')) {
      if (token !== `</${tag}>` || stack.pop() !== tag) fail('Unbalanced XML metadata.');
    } else {
      if (!stack.length && (roots++ !== 0 || tag !== root)) fail('Unexpected XML root.');
      const attrs = token.slice(tag.length + 1, token.endsWith('/>') ? -2 : -1);
      const attrPattern = /\s+([A-Za-z_][\w.-]*)\s*=\s*("[^"<>]*"|'[^'<>]*')/g;
      let consumed = 0; const seen = new Set<string>();
      for (const attr of attrs.matchAll(attrPattern)) {
        if (attrs.slice(consumed, attr.index).trim() || seen.has(attr[1]!)) fail('Malformed XML attributes.');
        seen.add(attr[1]!); consumed = attr.index! + attr[0].length;
        if (attr[1] === 'xmlns' && attr[2]!.slice(1, -1) !== NS) fail('Unexpected XML namespace.');
      }
      if (attrs.slice(consumed).trim()) fail('Unsupported XML attributes.');
      if (!token.endsWith('/>')) stack.push(tag);
    }
    previous = match.index! + token.length;
  }
  if (stack.length || roots !== 1 || text.slice(previous).trim()) fail('Incomplete XML metadata.');
  return text;
}

function makeWorksheet(layout: LayoutResult): string {
  const sheet = layout.sheet;
  integer(sheet.max_row, 1, 1048576, 'sheet height'); integer(sheet.max_col, 1, 16384, 'sheet width');
  const styleIds = new Set(layout.styles.map(s => s.style_id));
  if (!styleIds.size || styleIds.size !== layout.styles.length || layout.styles.some((s, i) => s.style_id !== i)) fail('Style IDs must be contiguous and unique.');
  const texts = new Map<string, string>();
  const unitRanges = new Map<string, Rect>();
  for (const unit of layout.units) {
    if (!unit.unit_id || texts.has(unit.unit_id) || typeof unit.body_text !== 'string') fail('Invalid or repeated document unit.');
    if (createHash('sha256').update(unit.body_text).digest('hex') !== unit.content_sha256) fail('Document text checksum mismatch: ' + unit.unit_id);
    let text = unit.body_text;
    const insertions = (unit.displayInsertions ?? []).map((v, index) => ({ ...v, index }));
    for (const item of insertions) {
      integer(item.offset, 0, text.length, 'display insertion offset');
      if (typeof item.text !== 'string') fail('Invalid display insertion text.');
      const before = text.charCodeAt(item.offset - 1), after = text.charCodeAt(item.offset);
      if (before >= 0xd800 && before <= 0xdbff && after >= 0xdc00 && after <= 0xdfff) fail('Display insertion splits a surrogate pair.');
    }
    insertions.sort((a, b) => b.offset - a.offset || b.index - a.index);
    for (const item of insertions) text = text.slice(0, item.offset) + item.text + text.slice(item.offset);
    texts.set(unit.unit_id, spreadsheetText(text));
    const bounds = range(unit.source_range), anchor = range(unit.source_cell);
    if (bounds.row !== anchor.row || bounds.col !== anchor.col || anchor.row !== anchor.lastRow || anchor.col !== anchor.lastCol) fail('Unit anchor differs from its range.');
    unitRanges.set(unit.unit_id, bounds);
  }
  const merges = sheet.merges.map(m => range(m.range_ref)).sort((a, b) => a.row - b.row || a.col - b.col);
  let active: Rect[] = [];
  for (const current of merges) {
    if (current.lastRow > sheet.max_row || current.lastCol > sheet.max_col || (current.row === current.lastRow && current.col === current.lastCol)) fail('Invalid merged range.');
    active = active.filter(m => m.lastRow >= current.row);
    if (active.some(m => m.col <= current.lastCol && current.col <= m.lastCol)) fail('Overlapping merged ranges.');
    active.push(current);
  }
  const rows = new Map<number, { height: number; cells: string[] }>();
  for (const row of sheet.rows) {
    integer(row.row_no, 1, sheet.max_row, 'layout row');
    if (rows.has(row.row_no) || !Number.isFinite(row.height_pt) || row.height_pt <= 0 || row.height_pt > 409.5) fail('Invalid or duplicate row layout.');
    rows.set(row.row_no, { height: row.height_pt, cells: [] });
  }
  const cells = sheet.cell_records.map(c => [...c] as typeof c);
  let cellCount = cells.length;
  for (const [row, left, right, type, style] of sheet.blank_runs) {
    integer(row, 1, sheet.max_row, 'blank row'); integer(left, 1, sheet.max_col, 'blank column'); integer(right, left, sheet.max_col, 'blank range');
    cellCount += right - left + 1;
    if (cellCount > MAX_CELLS) fail('Too many worksheet cells.');
    if (type !== 'blank') fail('Invalid blank-run type.');
    for (let column = left; column <= right; column++) cells.push([row, column, 'blank', null, null, style, null]);
  }
  if (cellCount > MAX_CELLS) fail('Too many worksheet cells.');
  cells.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const anchors = new Set<string>(); let prior = ''; let mergeIndex = 0; active = [];
  for (const [row, column, type, value, formula, style, unitId] of cells) {
    integer(row, 1, sheet.max_row, 'cell row'); integer(column, 1, sheet.max_col, 'cell column');
    if (formula != null || value != null) fail('Only unit-backed text and blank cells are supported.');
    if (!styleIds.has(style)) fail('Cell references a missing style.');
    const address = columnName(column) + row;
    if (address === prior) fail('Duplicate cell address.'); prior = address;
    const target = rows.get(row); if (!target) fail('Missing row layout.');
    while (mergeIndex < merges.length && merges[mergeIndex]!.row <= row) active.push(merges[mergeIndex++]!);
    active = active.filter(m => m.lastRow >= row);
    const merged = active.find(m => m.col <= column && column <= m.lastCol);
    const attributes = ` r="${address}" s="${style}"`;
    if (type === 'text') {
      if (typeof unitId !== 'string' || !texts.has(unitId) || anchors.has(unitId)) fail('Missing or multiply rendered document unit.');
      const bounds = unitRanges.get(unitId)!;
      if (bounds.row !== row || bounds.col !== column || bounds.lastRow > sheet.max_row || bounds.lastCol > sheet.max_col) fail('Unit/cell address mismatch.');
      if (merged ? merged.ref !== bounds.ref : bounds.row !== bounds.lastRow || bounds.col !== bounds.lastCol) fail('Unit/merge range mismatch.');
      anchors.add(unitId);
      // Even text beginning with =, +, -, or @ is a literal inline string.
      target.cells.push(`<c${attributes} t="inlineStr"><is><t xml:space="preserve">${texts.get(unitId)!}</t></is></c>`);
    } else if (type === 'blank' && unitId == null) target.cells.push(`<c${attributes}/>`);
    else fail('Unsupported cell type.');
  }
  if (anchors.size !== texts.size) fail('Not every document unit has a render cell.');
  const children: Array<{ tag: string; text: string }> = [];
  const usedSettings = new Set<string>();
  for (const setting of sheet.settings) {
    if (!settingsOrder.includes(setting.tag) || ['cols', 'sheetData', 'mergeCells'].includes(setting.tag) || usedSettings.has(setting.tag)) fail('Unsupported or repeated worksheet setting.');
    usedSettings.add(setting.tag);
    const text = generatedXml(setting.xml_text, setting.tag, settingTags);
    // Compute the dimension ourselves rather than accepting stale coordinates.
    children.push({ tag: setting.tag, text: setting.tag === 'dimension' ? `<dimension ref="A1:${columnName(sheet.max_col)}${sheet.max_row}"/>` : text });
  }
  let lastColumn = 0;
  const columns = [...sheet.columns].sort((a, b) => a.min_col - b.min_col).map(c => {
    integer(c.min_col, lastColumn + 1, sheet.max_col, 'column start'); integer(c.max_col, c.min_col, sheet.max_col, 'column end');
    if (!Number.isFinite(c.width) || c.width <= 0 || c.width > 255) fail('Invalid column width.');
    lastColumn = c.max_col;
    return `<col min="${c.min_col}" max="${c.max_col}" width="${c.width}" customWidth="1"/>`;
  });
  if (columns.length) children.push({ tag: 'cols', text: '<cols>' + columns.join('') + '</cols>' });
  children.push({ tag: 'sheetData', text: '<sheetData>' + [...rows].sort(([a], [b]) => a - b).map(([n, r]) => `<row r="${n}" ht="${r.height}" customHeight="1">${r.cells.join('')}</row>`).join('') + '</sheetData>' });
  if (merges.length) children.push({ tag: 'mergeCells', text: `<mergeCells count="${merges.length}">` + merges.map(m => `<mergeCell ref="${m.ref}"/>`).join('') + '</mergeCells>' });
  children.sort((a, b) => settingsOrder.indexOf(a.tag) - settingsOrder.indexOf(b.tag));
  return XML + `<worksheet xmlns="${NS}">` + children.map(c => c.text).join('') + '</worksheet>';
}

const crcTable = Array.from({ length: 256 }, (_, i) => {
  let c = i; for (let j = 0; j < 8; j++) c = (c & 1) ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0;
});
function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff; for (const b of bytes) c = crcTable[(c ^ b) & 255]! ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0;
}
function zipParts(parts: ReadonlyMap<string, string>): Buffer {
  const entries: Buffer[] = [], central: Buffer[] = []; let offset = 0;
  for (const [name, text] of parts) {
    const filename = Buffer.from(name), raw = Buffer.from(text), data = deflateRawSync(raw, { level: 6 }), crc = crc32(raw);
    if (raw.length > 0xffffffff || data.length > 0xffffffff || offset > 0xffffffff) fail('Workbook exceeds ZIP32 limits.');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50); local.writeUInt16LE(20, 4); local.writeUInt16LE(0x0800, 6); local.writeUInt16LE(8, 8);
    local.writeUInt16LE(33, 12); local.writeUInt32LE(crc, 14); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(raw.length, 22); local.writeUInt16LE(filename.length, 26);
    entries.push(local, filename, data);
    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50); dir.writeUInt16LE(20, 4); dir.writeUInt16LE(20, 6); dir.writeUInt16LE(0x0800, 8); dir.writeUInt16LE(8, 10);
    dir.writeUInt16LE(33, 14); dir.writeUInt32LE(crc, 16); dir.writeUInt32LE(data.length, 20); dir.writeUInt32LE(raw.length, 24); dir.writeUInt16LE(filename.length, 28); dir.writeUInt32LE(offset, 42);
    central.push(dir, filename); offset += local.length + filename.length + data.length;
  }
  const directory = Buffer.concat(central), end = Buffer.alloc(22);
  if (offset + directory.length > 0xffffffff || parts.size > 65535) fail('Workbook exceeds ZIP32 limits.');
  end.writeUInt32LE(0x06054b50); end.writeUInt16LE(parts.size, 8); end.writeUInt16LE(parts.size, 10); end.writeUInt32LE(directory.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...entries, directory, end]);
}

/** Render a fresh single-sheet XLSX. Accepts buildLayout output, not arbitrary raw OOXML. */
export function renderXlsx(layout: LayoutResult, options: XlsxOptions = {}): Uint8Array {
  if (!layout || layout.format !== 'doc2excel-layout/1' || !layout.sheet || !Array.isArray(layout.units)) fail('Unsupported layout format.');
  const name = options.sheetName ?? layout.sheet.name ?? 'Document';
  if (typeof name !== 'string' || !name.trim() || name.length > 31 || /[\\/*?:\[\]\u0000-\u001F\uFFFE\uFFFF]/.test(name) || name.startsWith("'") || name.endsWith("'") || hasUnpairedSurrogate(name)) fail('Invalid worksheet name.');
  const styles = layout.compatibility_parts.filter(p => p.path === 'xl/styles.xml');
  if (styles.length !== 1 || layout.compatibility_parts.some(p => p.path !== 'xl/styles.xml')) fail('Required generated styles are missing, duplicated, or accompanied by unsupported OOXML parts.');
  const styleXml = generatedXml(styles[0]!.xml_text, 'styleSheet', styleTags);
  const xfs = /<cellXfs\s+count="([0-9]+)"\s*>([\s\S]*?)<\/cellXfs>/.exec(styleXml);
  if (!xfs || Number(xfs[1]) !== layout.styles.length || (xfs[2]!.match(/<xf(?:\s|\/|>)/g) ?? []).length !== layout.styles.length) fail('Style XML does not match the style records.');
  for (const [container, child, reference] of [['fonts', 'font', 'fontId'], ['fills', 'fill', 'fillId'], ['borders', 'border', 'borderId']] as const) {
    const group = new RegExp(`<${container}\\s+count="([0-9]+)"\\s*>([\\s\\S]*?)<\\/${container}>`).exec(styleXml);
    if (!group || Number(group[1]) < 1 || (group[2]!.match(new RegExp(`<${child}(?:\\s|\\/|>)`, 'g')) ?? []).length !== Number(group[1])) fail('Invalid style component count: ' + container);
    for (const match of styleXml.matchAll(new RegExp(`\\b${reference}="([0-9]+)"`, 'g'))) integer(Number(match[1]), 0, Number(group[1]) - 1, reference);
  }
  const worksheet = makeWorksheet(layout);
  // Fonts and RGB colors are explicitly defined by buildLayout; a theme is optional.
  const parts = new Map<string, string>([
    ['[Content_Types].xml', XML + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
    ['_rels/.rels', XML + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RNS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', XML + `<workbook xmlns="${NS}" xmlns:r="${RNS}"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="${xml(name)}" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', XML + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RNS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${RNS}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', XML + styleXml], ['xl/worksheets/sheet1.xml', worksheet],
  ]);
  return zipParts(parts);
}
