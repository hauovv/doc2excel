import type { DocumentSource, SourceBlock, SourceParagraph, SourceTableData } from './types.ts';

export interface PdfTableRegionOptions { format?: string; sections?: DocumentSource['sections'] }
export interface PdfTableRegion { tables: SourceBlock[]; paragraphs: SourceParagraph[] }
interface Entry { block: SourceBlock; index: number; data: SourceTableData; header: string; font: number }
type Box = [number, number, number, number];
const finite = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);
const table = (b: SourceBlock): boolean => b.type === 'table' || !!b.table || Array.isArray(b.cells);
const compact = (text: string): string => text.replace(/\s+/g, '');
const explicitBoundary = /^(?:[<〈《【\[［]\s*(?:별\s*[표지]|표\s*\d)|별\s*[표지](?:\s|\d)|[□■]\s*\S|제\s*\d+(?:\s*의\s*\d+)?\s*[장절조](?:\s|[（(])|부\s*칙|목\s*차)/;

function bounds(p: SourceParagraph): Box | undefined {
  const b = p.sourceBboxPt;
  if (Array.isArray(b) && b.length === 4 && b.every(finite) && b[2]! > b[0]! && b[3]! > b[1]!) return b as Box;
}
function cellText(cell: NonNullable<SourceTableData['cells']>[number]): string {
  return compact((cell.paragraphs ?? []).map(p => p.text ?? '').join('\n') || cell.text || '');
}
function entry(block: SourceBlock, index: number): Entry | undefined {
  if (!table(block) || !bounds(block) || !Number.isInteger(block.sourcePage)) return;
  const data = block.table ?? block;
  const ps = (data.cells ?? []).flatMap(c => c.paragraphs ?? []);
  // The inferred regions are limited to native PDF glyph extraction. OCR or
  // unrelated document tables still use the caller's ordinary table grouping.
  if (!ps.some(p => p.sourceMethod === 'pdf-text-layer') || ps.some(p => p.sourceMethod === 'ocr')) return;
  const headerCells = (data.cells ?? []).filter(c => c.row < 3).sort((a, b) => a.row - b.row || a.col - b.col);
  const header = JSON.stringify(headerCells.map(c => [c.row, c.col, c.rowSpan ?? 1, c.colSpan ?? 1, cellText(c)]));
  const sizes = headerCells.flatMap(c => c.paragraphs ?? []).map(p => p.style?.fontSizePt).filter(finite);
  return { block, index, data, header, font: sizes.length ? Math.max(...sizes) : 11 };
}
function inferenceHeader(e: Entry): boolean {
  if (!finite(e.data.cols) || e.data.cols < 3 || !e.data.columnWidthsPt || e.data.columnWidthsPt.length !== e.data.cols || e.data.columnWidthsPt.some(w => !finite(w) || w <= 0)) return false;
  const text = (e.data.cells ?? []).filter(c => c.row < 3).map(cellText).join('|');
  // Require two distinct column-label classes. A wide body table alone is not
  // sufficient evidence that prose below it belongs inside the same table.
  const labels = [/번호|구분|항목/, /업무|내용|사항/, /비고|결재|직위|직급|부서|지점|담당|성명/];
  return labels.filter(pattern => pattern.test(text)).length >= 2;
}
function captionOrBodyBoundary(p: SourceParagraph, e: Entry): boolean {
  const text = (p.text ?? '').trim();
  if (!text) return false;
  if (explicitBoundary.test(text)) return true;
  if (/^(?:※|㈜|주\s*\d+[.)]|\(?주\d+\)?)/.test(text)) return false;
  // A short, enlarged independent heading is a boundary even without a label.
  // Do not confuse an inferred centered body line with a heading.
  return text.length <= 80 && !text.includes('\n') && !/[◯○\u3000]/.test(text) &&
    finite(p.style?.fontSizePt) && p.style.fontSizePt >= e.font + 1 &&
    (p.style.bold === true || p.style.align === 'center');
}
function footer(p: SourceParagraph, e: Entry, options: PdfTableRegionOptions): boolean {
  const text = (p.text ?? '').trim(), match = /^[-–—]?\s*(\d{1,4})\s*[-–—]?$/.exec(text);
  if (!match || Number(match[1]) !== p.sourcePage) return false;
  const b = bounds(p), frame = bounds(e.block)!;
  if (!b) return false;
  const page = Number.isInteger(p.sectionIndex) ? options.sections?.[p.sectionIndex!]?.page : undefined;
  if (finite(page?.widthPt) && finite(page?.heightPt)) return b[1] >= page.heightPt * .9 && Math.abs((b[0] + b[2]) / 2 - page.widthPt / 2) <= page.widthPt * .12;
  return /^[-–—]\s*\d+\s*[-–—]$/.test(text) && p.style?.align === 'center' &&
    Math.abs((b[0] + b[2]) / 2 - (frame[0] + frame[2]) / 2) < (frame[2] - frame[0]) * .15;
}
function sameHeader(a: Entry, b: Entry): boolean {
  if (!inferenceHeader(a) || !inferenceHeader(b) || a.header !== b.header || a.data.cols !== b.data.cols || b.block.sourcePage !== a.block.sourcePage! + 1) return false;
  const first = bounds(a.block)!, next = bounds(b.block)!;
  return Math.abs(first[0] - next[0]) <= 1 && Math.abs(first[2] - next[2]) <= 1 &&
    a.data.columnWidthsPt!.every((width, i) => Math.abs(width - b.data.columnWidthsPt![i]!) <= .75);
}
function tail(blocks: readonly SourceBlock[], e: Entry, options: PdfTableRegionOptions): SourceParagraph[] {
  const result: SourceParagraph[] = [], frame = bounds(e.block)!;
  for (let i = e.index + 1; i < blocks.length; i++) {
    const p = blocks[i]!;
    if (table(p) || p.sourcePage !== e.block.sourcePage) break;
    if (footer(p, e, options)) break;
    if (!p.text?.trim()) continue;
    if (captionOrBodyBoundary(p, e)) break;
    const b = bounds(p);
    if (p.type !== 'paragraph' || p.sourceMethod !== 'pdf-text-layer' || !b ||
      b[1] < frame[3] - 2 || b[0] < frame[0] - 3 || b[2] > frame[2] + 3) break;
    result.push(p);
  }
  return result;
}
function hasColumnEvidence(paragraphs: readonly SourceParagraph[]): boolean {
  let marks = 0, spacedLines = 0;
  for (const p of paragraphs) for (const line of (p.text ?? '').split(/\r\n|\r|\n/)) {
    // A bullet preceding ordinary prose is not an approval-column mark.
    if (!/^\s*[◯○]\s*[가-힣A-Za-z]/.test(line)) marks += (line.match(/[◯○]/g) ?? []).length;
    if (/\S\u3000+\S/.test(line)) spacedLines++;
  }
  return marks >= 2 || spacedLines >= 2;
}

/** Group native PDF table fragments for selection without changing source or layout units. */
export function planPdfTableRegions(blocks: readonly SourceBlock[], options: PdfTableRegionOptions): PdfTableRegion[] {
  if (options.format?.toLowerCase() !== 'pdf') return [];
  const entries = blocks.flatMap((block, index) => { const item = entry(block, index); return item ? [item] : []; });
  const grouped: Entry[][] = [];
  for (const current of entries) {
    const group = grouped.at(-1), previous = group?.at(-1);
    const between = previous ? blocks.slice(previous.index + 1, current.index) : [];
    if (previous && sameHeader(previous, current) && !between.some(p => table(p) || captionOrBodyBoundary(p, current))) group!.push(current);
    else grouped.push([current]);
  }
  return grouped.map(group => {
    const tails = group.map(e => tail(blocks, e, options));
    // Evidence is assessed over the logical multi-page table. This lets a final
    // page contain only footnotes, while an ordinary table followed by prose
    // remains a table-only region.
    const expanded = group.every(inferenceHeader) && hasColumnEvidence(tails.flat());
    return { tables: group.map(e => e.block), paragraphs: expanded ? tails.flat() : [] };
  });
}
