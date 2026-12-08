import type { SourceBlock, SourceParagraph } from './types.ts';

export interface ParagraphGeometryOptions {
  format?: string;
  measureWidth: (text: string) => number;
  enabled?: boolean;
}

export interface ParagraphGeometry {
  additionalLeftPt: number;
  displayEdits: Array<{ offset: number; deleteCount: number; text: string }>;
  continuationOf: string;
}

interface Segment { vertpos: number; vertsize: number; spacing: number }
interface Anchor { paragraph: SourceParagraph; prefix: string; spaces: number }

const leadingSpaces = (text: string): number => /^ */.exec(text)![0].length;
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);
const table = (block: SourceBlock): boolean => block.type === 'table' || !!block.table || Array.isArray(block.cells);
const ordinary = (p: SourceParagraph): boolean => {
  const style = p.style;
  return !!style && style.bold !== true && ['left', 'justify'].includes(String(style.align).toLowerCase()) && finite(style.indentPt) && style.indentPt < 0;
};
function segments(p: SourceParagraph): Segment[] | undefined {
  if (!Array.isArray(p.lineSegments) || !p.lineSegments.length) return;
  const values = p.lineSegments as Array<Record<string, unknown>>;
  if (values.some(v => !v || !finite(v.vertpos) || !finite(v.vertsize) || !finite(v.spacing) || v.vertsize <= 0 || v.spacing < 0)) return;
  return values as unknown as Segment[];
}
function adjacent(previous: SourceParagraph, current: SourceParagraph): boolean {
  if (!Number.isInteger(previous.sourceIndex) || current.sourceIndex !== (previous.sourceIndex as number) + 1) return false;
  if (!Number.isInteger(previous.sectionIndex) || previous.sectionIndex !== current.sectionIndex || current.pageBreak || current.columnBreak) return false;
  if (previous.sourcePage !== current.sourcePage) return false;
  if (previous.style?.marginLeftPt !== current.style?.marginLeftPt || previous.style?.fontSizePt !== current.style?.fontSizePt || previous.style?.fontName !== current.style?.fontName) return false;
  const before = segments(previous), after = segments(current);
  if (!before || !after) return false;
  const last = before.at(-1)!, first = after[0]!;
  const advance = last.vertsize + last.spacing, distance = first.vertpos - last.vertpos;
  // Coordinates use the same source unit; no source-unit-to-point assumption is needed.
  return distance > 0 && Math.abs(distance - advance) <= Math.max(1, advance * .08);
}

/** Plan a narrowly evidenced continuation correction without changing source text or source IDs. */
export function planParagraphGeometry(blocks: readonly SourceBlock[], options: ParagraphGeometryOptions): Map<SourceParagraph, ParagraphGeometry> {
  const result = new Map<SourceParagraph, ParagraphGeometry>();
  if (options.enabled === false || !['hwp', 'hwpx'].includes(String(options.format).toLowerCase())) return result;
  const idCounts = new Map<string, number>();
  for (const block of blocks) if (block.id) idCounts.set(block.id, (idCounts.get(block.id) ?? 0) + 1);
  let previous: SourceParagraph | undefined, anchor: Anchor | undefined;
  for (const block of blocks) {
    if (!block.id || idCounts.get(block.id) !== 1 || table(block) || typeof block.text !== 'string' || !block.text.trim() || !ordinary(block)) { previous = undefined; anchor = undefined; continue; }
    const text = block.text;
    // Decimal outline numbers only. Dates, headings, bullets and legal article labels stay untouched.
    const marker = /^( *)(\d+(?:\.\d+){1,5})( +)/.exec(text);
    if (marker && block.id) {
      anchor = { paragraph: block, prefix: marker[0], spaces: marker[1]!.length };
      previous = block;
      continue;
    }
    const spaces = leadingSpaces(text), body = text.slice(spaces);
    const bodyStart = /^\p{L}/u.test(body) && !/^(?:제\s*\d+\s*[장절조]|부\s*칙|별\s*[표지]|목\s*차|[가-힣A-Za-z][.)]\s)/.test(body);
    if (anchor && previous && spaces >= 3 && spaces >= anchor.spaces + 3 && bodyStart && adjacent(previous, block)) {
      const width = options.measureWidth(anchor.prefix);
      if (!Number.isFinite(width) || width < 0) throw new Error('Continuation text width must be a finite, nonnegative number.');
      result.set(block, { additionalLeftPt: width, displayEdits: [{ offset: 0, deleteCount: spaces, text: '' }], continuationOf: anchor.paragraph.id! });
      previous = block;
    } else { previous = undefined; anchor = undefined; }
  }
  return result;
}
