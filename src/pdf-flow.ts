import type { DisplayEdit, DocumentSource, SourceBlock, SourceParagraph } from './types.ts';
import { pdfBodyKind } from './pdf-alignment.ts';

export interface PdfFlowOptions {
  format?: string;
  enabled?: boolean;
  /** Required for page-footer and cross-page evidence; dimensions are never guessed. */
  sections?: DocumentSource['sections'];
}
export interface PdfParagraphFlow { displayEdits: DisplayEdit[] }
export interface PdfContinuationGroup {
  /** An edge between source paragraphs, not a replacement for either source ID. */
  anchor: SourceParagraph;
  continuation: SourceParagraph;
  separator: '' | ' ';
  skippedFooters: SourceParagraph[];
}
export interface PdfFlowPlan {
  paragraphs: Map<SourceParagraph, PdfParagraphFlow>;
  continuationGroups: PdfContinuationGroup[];
  /** A presentation classification only; callers must retain the canonical units. */
  footers: Set<SourceParagraph>;
}

type Boundary = 'keep' | '' | ' ';
type Box = [number, number, number, number];
interface Corpus { words: Set<string>; forms: Set<string>; pairs: Set<string> }
const suffixes = ['으로부터','에서는','으로는','에게는','하여야','하여도','하지','하는','한다','하여','되는','된다','되어','해야','한','된','할','될','으로','에서','에게','까지','부터','에는','에도','만을','은','는','이','가','을','를','의','에','도','와','과','로'];
function wordForms(word:string):string[]{
  const result=[word];
  for(const suffix of suffixes)if(word.endsWith(suffix)&&word.length-suffix.length>=2)result.push(word.slice(0,-suffix.length));
  return result;
}
const isNumber = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);
const isTable = (p: SourceBlock): boolean => p.type === 'table' || !!p.table || Array.isArray(p.cells);
const lineStart = /^(?:제\s*\d+(?:\s*의\s*\d+)?\s*[장절조](?=\s|[（(])|[①-㊿]|\d+(?:\s*의\s*\d+|\.\d+)*[.)]\s|[가-하][.)](?=\s|[「“"'(])|\([\d가-하]+\)|[•●○◯※■□▪▶]|[［\[]|부\s*칙|별\s*[표지]|목\s*차|(?:제\s*정|개\s*정|전부\s*개정)\s*\(?\d)/;
const heading = /^(?:제\s*\d+(?:\s*의\s*\d+)?\s*[장절](?=\s|$)|부\s*칙|별\s*[표지]|목\s*차|(?:제\s*정|개\s*정|전부\s*개정)\s*\(?\d)/;
const sentenceEnd = /[.!?。][”’"')\]]?$/;
const endingBeforeAmendment = /^다\.[(（](?:개정|신설|삭제|전문개정)/;

function box(p: SourceParagraph): Box | undefined {
  const b = p.sourceBboxPt;
  if (Array.isArray(b) && b.length === 4 && b.every(isNumber) && b[2]! > b[0]! && b[3]! > b[1]!) return b as Box;
}
function font(p: SourceParagraph): number | undefined {
  const value = p.style?.fontSizePt;
  return isNumber(value) && value > 0 ? value : undefined;
}
function pageSize(p: SourceParagraph, options: PdfFlowOptions): { width: number; height: number } | undefined {
  if (!Number.isInteger(p.sectionIndex)) return;
  const page = options.sections?.[p.sectionIndex!]?.page;
  if (isNumber(page?.widthPt) && isNumber(page?.heightPt) && page.widthPt > 0 && page.heightPt > 0) return { width: page.widthPt, height: page.heightPt };
}
function sourceParagraphs(blocks: readonly SourceBlock[]): SourceParagraph[] {
  const result: SourceParagraph[] = [];
  for (const block of blocks) {
    if (!isTable(block)) { result.push(block); continue; }
    for (const cell of (block.table ?? block).cells ?? []) {
      result.push(...cell.paragraphs ?? []);
      result.push(...sourceParagraphs(cell.nestedTables ?? []));
    }
  }
  return result;
}
function corpusOf(paragraphs: readonly SourceParagraph[]): Corpus {
  const words = new Set<string>(), forms = new Set<string>(), pairs = new Set<string>();
  for (const p of paragraphs) {
    const text = p.text ?? '';
    let previous: RegExpMatchArray | undefined;
    for (const match of text.matchAll(/[가-힣]+/g)) {
      words.add(match[0]);
      for(const form of wordForms(match[0]))forms.add(form);
      if (previous && /^[ \t]+$/.test(text.slice(previous.index! + previous[0].length, match.index))) pairs.add(previous[0] + '\0' + match[0]);
      previous = match;
    }
  }
  return { words, forms, pairs };
}
function prose(p: SourceParagraph): boolean {
  const text = p.text;
  const bounds = box(p), size = font(p);
  if (p.type !== 'paragraph' || p.sourceMethod !== 'pdf-text-layer' || typeof text !== 'string' || !text.trim() || !bounds || !size || p.style?.bold === true) return false;
  // A PDF table can be emitted as a top-level paragraph. Column spacing and
  // decision circles are stronger evidence than its parser-assigned type.
  if (/[\t\u3000◯○●■□]/.test(text) || / {3,}/.test(text) || heading.test(text.trimStart())) return false;
  return true;
}
function boundary(left: string, right: string, corpus: Corpus): Boundary {
  const before = left.trimEnd(), after = right.trimStart();
  if (!before || !after) return 'keep';
  const a = /([가-힣]+)$/.exec(before)?.[1], b = /^([가-힣]+)/.exec(after)?.[1];
  // Removing the entire right token would merely rediscover the left token
  // in this very line ("담당자가\n이 기준" -> "담당자가이"). Require
  // independent evidence containing at least one character from both sides.
  const joinedEvidence = !!a && !!b && wordForms(a + b).some(form=>form.length>a.length&&corpus.forms.has(form));
  const spacedEvidence = !!a && !!b && corpus.pairs.has(a + '\0' + b);
  const corroborated = joinedEvidence && !spacedEvidence;
  // A list item "다. ..." stays independent; only the compact sentence ending
  // before a revision note can be recognized as an interrupted word.
  const terminalFragment = endingBeforeAmendment.test(after) && corroborated;
  if (lineStart.test(after) && !terminalFragment) return 'keep';
  // A cover-page history may spell "개 정" deliberately; that evidence must
  // not override an explicitly opened inline "(개\n정 YYYY...)" annotation.
  const revisionStart = /[（(]\s*(개|신|삭)$/.exec(before)?.[1];
  const revisionEnd = /^(정|설|제)\s+\d/.exec(after)?.[1];
  if (revisionStart && revisionEnd && ['개정', '신설', '삭제'].includes(revisionStart + revisionEnd)) return '';
  if (joinedEvidence && spacedEvidence) return 'keep';
  if (/[（(](?:개정|신설|삭제|전문개정)\s*$/.test(before) && /^\d/.test(after)) return ' ';
  if (/[（(](?:개정|신설|삭제)[^）)]*\d[.,]$/.test(before) && /^\d/.test(after)) return before.endsWith(',') ? ' ' : '';
  if (sentenceEnd.test(before) || /[\]］]$/.test(before)) return 'keep';
  if (a&&b&&/^(?:이|그|본)$/.test(b)&&/(?:은|는|이|가|을|를|에서|에게|의)$/.test(a)) return ' ';
  if (a&&b==='그'&&/(?:등|중|후)$/.test(a)) return ' ';
  if (a&&b==='한'&&/(?:은|는|에서)$/.test(a)) return ' ';
  if (corroborated) return '';
  if (/[,，]$/.test(before)) return ' ';
  if (/[·ㆍ]$/.test(before)) return '';

  // A wrapped revision label/date is part of its existing annotation, whereas
  // an annotation beginning on the next line was protected above.
  if (a && b) {
    if (corpus.pairs.has(a + '\0' + b)) return ' ';
    // Narrow grammatical evidence for a syllable split, not a general Korean
    // whitespace fixer. Unknown compounds such as 영업수\n지 remain untouched.
    if (/(?:없|있|않|하|되|받|주|보|같|옳|좋|작|크|많)$/.test(a) && /^[은을는던며고여어아]$/.test(b)) return '';
    if (/(?:은|는|을|한|된|할|될)$/.test(a) && /^(?:것(?:은|을|이|일|으로)?|경우(?:에는|에|는|의)?|때(?:에는|에|는)?|사항(?:은|을|이|의)?|내용(?:은|을|이|의)?|수|바|등|중)$/.test(b)) return ' ';
    if (/^등(?:에|의|은|을|이|도|으로)?$/.test(b)) return ' ';
    if (/^(?:따른|관한|대한|위한|통한|의한|없는|있는|같은|하는|되는)$/.test(a)) return ' ';
    if (/(?:이|가|은|는)$/.test(a)&&/^(?:없|있)/.test(b)) return ' ';
    if (/(?:을|를)$/.test(a)&&/^(?:목적으로|위하여|위해|통하여|통해|기준으로|대상으로)$/.test(b)) return ' ';
    if (/^(?:및|또는|그리고|다만)$/.test(b)) return ' ';
  }
  return 'keep';
}
function displayEdits(p: SourceParagraph, corpus: Corpus): DisplayEdit[] {
  const text = p.text!, edits: DisplayEdit[] = [];
  const bounds = box(p)!, size = font(p)!;
  if (bounds[2] - bounds[0] < size * 16) return edits;
  const breaks = [...text.matchAll(/\r\n|\r|\n/g)];
  for (let i = 0; i < breaks.length; i++) {
    const br = breaks[i]!, start = br.index!, end = start + br[0].length;
    const left = text.slice(i ? breaks[i - 1]!.index! + breaks[i - 1]![0].length : 0, start);
    const right = text.slice(end, breaks[i + 1]?.index ?? text.length);
    // Short standalone lines and blank lines are more likely structural. An
    // open revision annotation is the sole short-line exception.
    if (left.trim().length < 20 && !/[（(](?:개정|신설|삭제)[^）)]*$/.test(left)) continue;
    const replacement = boundary(left, right, corpus);
    if (replacement !== 'keep') edits.push({ offset: start, deleteCount: br[0].length, text: /[ \t]$/.test(left) || /^[ \t]/.test(right) ? '' : replacement });
  }
  return edits;
}
function isFooter(p: SourceParagraph, options: PdfFlowOptions): boolean {
  if (p.sourceMethod !== 'pdf-text-layer' || p.type !== 'paragraph' || !Number.isInteger(p.sourcePage)) return false;
  const match = /^\s*(?:[-–—]\s*)?(\d{1,4})(?:\s*[-–—])?\s*$/.exec(p.text ?? '');
  const bounds = box(p), page = pageSize(p, options);
  return !!match && Number(match[1]) === p.sourcePage && !!bounds && !!page &&
    bounds[1] >= page.height * .9 && bounds[3] <= page.height &&
    Math.abs((bounds[0] + bounds[2]) / 2 - page.width / 2) <= page.width * .12;
}
function crossPage(previous: SourceParagraph, current: SourceParagraph, skipped: SourceParagraph[], options: PdfFlowOptions, corpus: Corpus): PdfContinuationGroup | undefined {
  if (!prose(previous) || !prose(current) || !Number.isInteger(previous.sourcePage) || current.sourcePage !== previous.sourcePage! + 1 ||
    !Number.isInteger(previous.sourceIndex) || current.sourceIndex !== (previous.sourceIndex as number) + skipped.length + 1 ||
    current.sectionIndex !== previous.sectionIndex! + 1 || current.pageBreak || current.columnBreak) return;
  const before = box(previous)!, after = box(current)!, firstPage = pageSize(previous, options), secondPage = pageSize(current, options);
  const firstFont = font(previous)!, secondFont = font(current)!;
  if (!firstPage || !secondPage || before[3] < firstPage.height * .82 || after[1] > secondPage.height * .15 ||
    before[2] - before[0] < firstPage.width * .65 || Math.abs(before[0] - after[0]) > firstFont * 1.5 ||
    Math.abs(firstFont - secondFont) > .5 || previous.style?.fontName !== current.style?.fontName) return;
  if (skipped.some(p => p.sourcePage !== previous.sourcePage)) return;
  const left = previous.text!.split(/\r\n|\r|\n/).at(-1)!, right = current.text!.split(/\r\n|\r|\n/)[0]!;
  const a = /([가-힣]+)$/.exec(left.trimEnd())?.[1], b = /^([가-힣]+)/.exec(right.trimStart())?.[1];
  // Across pages only a corroborated split word is strong enough. A normal
  // space-joined continuation can also be a new paragraph and remains separate.
  if (!a || !b || Math.min(a.length, b.length) > 2 || !corpus.words.has(a + b) || boundary(left, right, corpus) !== '') return;
  return { anchor: previous, continuation: current, separator: '', skippedFooters: [...skipped] };
}

/** Text-layer extractors sometimes split every physical line into a paragraph.
 * Join only adjacent full-width lines in an established numbered body item.
 * Geometry and lexical evidence are both required; a centered title, a new
 * numbered item, unknown compound, blank gap or table boundary is not enough.
 */
function samePage(previous: SourceParagraph, current: SourceParagraph, inBody: boolean, options: PdfFlowOptions, corpus: Corpus): PdfContinuationGroup | undefined {
  if (!inBody || !prose(previous) || !prose(current) || !Number.isInteger(previous.sourcePage) ||
    previous.sourcePage !== current.sourcePage || previous.sectionIndex !== current.sectionIndex ||
    !Number.isInteger(previous.sourceIndex) || current.sourceIndex !== (previous.sourceIndex as number) + 1 ||
    current.pageBreak || current.columnBreak) return;
  const before = box(previous)!, after = box(current)!, page = pageSize(previous, options);
  const size = font(previous)!, currentSize = font(current)!;
  if (!page || Math.abs(size - currentSize) > .5 || previous.style?.fontName !== current.style?.fontName) return;
  const margins = options.sections?.[previous.sectionIndex!]?.page?.marginsPt;
  if (!isNumber(margins?.left) || !isNumber(margins?.right)) return;
  const usableWidth = page.width - margins.left - margins.right, gap = after[1] - before[3];
  if (usableWidth <= 0 || before[2] - before[0] < usableWidth * .88 ||
    before[2] < page.width - margins.right - size * 1.5 ||
    after[0] - before[0] < -size * 1.5 || after[0] - before[0] > size * (pdfBodyKind(previous.text) ? 4 : 1.5) ||
    gap < -size * .15 || gap > size * 1.15) return;
  const left = previous.text!.split(/\r\n|\r|\n/).at(-1)!, right = current.text!.split(/\r\n|\r|\n/)[0]!;
  if (left.trim().length < 20 || pdfBodyKind(right)) return;
  const separator = boundary(left, right, corpus);
  if (separator === 'keep') return;
  return { anchor: previous, continuation: current, separator: /[ \t]$/.test(left) || /^[ \t]/.test(right) ? '' : separator, skippedFooters: [] };
}

/** Infer presentation-only PDF flow. Source objects, text, IDs and hashes are never changed. */
export function planPdfFlow(blocks: readonly SourceBlock[], options: PdfFlowOptions = {}): PdfFlowPlan {
  const plan: PdfFlowPlan = { paragraphs: new Map(), continuationGroups: [], footers: new Set() };
  if (options.enabled === false || (options.format !== undefined && options.format.toLowerCase() !== 'pdf')) return plan;
  const paragraphs = sourceParagraphs(blocks), counts = new Map<string, number>();
  for (const p of paragraphs) if (p.id) counts.set(p.id, (counts.get(p.id) ?? 0) + 1);
  const unique = (p: SourceParagraph): boolean => !!p.id && counts.get(p.id) === 1;
  const corpus = corpusOf(paragraphs);
  let previous: SourceParagraph | undefined, skipped: SourceParagraph[] = [], inBody = false;
  for (const p of blocks) {
    if (isTable(p) || !unique(p)) { previous = undefined; skipped = []; inBody = false; continue; }
    if (isFooter(p, options)) { plan.footers.add(p); skipped.push(p); continue; }
    if (prose(p)) {
      const edits = displayEdits(p, corpus);
      if (edits.length) plan.paragraphs.set(p, { displayEdits: edits });
      if (previous) {
        const continuation = (skipped.length ? undefined : samePage(previous, p, inBody, options, corpus)) || crossPage(previous, p, skipped, options, corpus);
        if (continuation) plan.continuationGroups.push(continuation);
      }
      inBody = !!pdfBodyKind(p.text) || inBody;
      previous = p;
    } else { previous = undefined; inBody = false; }
    skipped = [];
  }
  return plan;
}
