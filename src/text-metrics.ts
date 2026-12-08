/** Portable text measurement. These estimates are not Excel's shaping engine. */
export interface TextMeasureStyle {
  fontName: string;
  fontSizePt: number;
  bold: boolean;
}
export type TextMeasure = (text: string, style: TextMeasureStyle) => number;
export interface TextWidthOptions {
  fontName?: string;
  fontSizePt?: number;
  bold?: boolean;
  /** Optional host font measurer; returns advance width in points. */
  measureText?: TextMeasure;
}
export interface TextMetricsOptions extends TextWidthOptions {
  widthPt: number;
  lineHeightMultiplier?: number;
  paddingPt?: number;
  horizontalPaddingPt?: number;
}
export interface TextHeightEstimate {
  heightPt: number;
  lineCount: number;
  contentWidthPt: number;
  maxLineWidthPt: number;
  profile: 'batang-advance/1' | 'generic-approximation/1' | 'custom';
  warnings: string[];
}

// Measured advance/em values for printable ASCII in Windows Batang Regular.
// Measurement: Pillow/FreeType at 1400 px, divided by 1400 (2026-12-05).
// Numeric measurements only: no font outlines, binaries or proprietary text.
// Font substitution, hinting, bold synthesis and Excel shaping may differ.
const batangAscii = [
  .33286,.31286,.41714,.62286,.56071,.85571,.83286,.25,.37714,.37714,.5,.83286,.29214,.625,.29214,.375,
  .59571,.59571,.59571,.59571,.59571,.59571,.59571,.59571,.59571,.59571,.33286,.33286,.625,.625,.625,.5,
  1,.73643,.70786,.70786,.73429,.67214,.64429,.74,.76571,.32643,.42571,.74643,.63857,.89429,.77571,.73643,
  .65429,.73857,.67214,.625,.75,.77571,.75,.945,.68786,.68571,.625,.5,1,.5,.5,.5,
  .58286,.54214,.57643,.54214,.57643,.57643,.365,.58286,.57429,.28929,.29214,.57214,.29214,.84571,.57,.58286,
  .57429,.57429,.43929,.51929,.35929,.56643,.57214,.80857,.60571,.58786,.5,.5,.58286,.5,.75,
] as const;
const punctuation: Readonly<Record<string, number>> = {
  '\u00a0': .5, '\u00b7': .33286, '\u2022': .375, '\u2013': .5, '\u2014': 1,
  '\u2018': .29214, '\u2019': .29214, '\u201c': .5, '\u201d': .5, '\u2026': 1,
};
const segmenter = new Intl.Segmenter('ko', { granularity: 'grapheme' });
const wide = /[\p{Script=Hangul}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Extended_Pictographic}\u3000-\u303f\uff01-\uff60]/u;
const onlyMarks = /^[\p{M}\u200b-\u200f\u2060\ufe0e\ufe0f]+$/u;
const isBatang = (name: string) => /^(?:바탕|batang)$/i.test(name.trim());
const graphemes = (value: string): string[] => Array.from(segmenter.segment(value), part => part.segment);
function nonnegative(value: number, label: string): number {
  if (!Number.isFinite(value) || value < 0) throw new Error(`Invalid ${label}.`);
  return value;
}
function styleFor(options: TextWidthOptions): TextMeasureStyle {
  const fontSizePt = options.fontSizePt ?? 14;
  if (!Number.isFinite(fontSizePt) || fontSizePt <= 0) throw new Error('Invalid font size.');
  return { fontName: options.fontName ?? '바탕', fontSizePt, bold: options.bold ?? false };
}
function glyphEm(glyph: string, batang: boolean): number {
  if (onlyMarks.test(glyph)) return 0;
  if (wide.test(glyph)) return 1;
  const cp = glyph.codePointAt(0)!;
  if (batang && cp >= 32 && cp <= 126) return batangAscii[cp - 32]!;
  if (punctuation[glyph] !== undefined) return punctuation[glyph]!;
  if (/^\s+$/u.test(glyph)) return .333;
  if (/^[ilI.,'`:;!|]$/u.test(glyph)) return .3;
  if (/^[MWmw@]$/u.test(glyph)) return .9;
  if (/^[A-Z]$/u.test(glyph)) return .7;
  if (/^\p{N}$/u.test(glyph)) return .6;
  return .55;
}

/** Maximum physical-line advance; explicit newlines are not horizontal glyphs. */
export function measureTextWidth(text: string, options: TextWidthOptions = {}): number {
  const style = styleFor(options), batang = isBatang(style.fontName);
  let maximum = 0;
  for (const line of text.split(/\r\n|\r|\n/)) {
    let width = 0;
    if (options.measureText && !line.includes('\t')) {
      width = nonnegative(options.measureText(line, style), 'measured text width');
    } else {
      const space = options.measureText ? nonnegative(options.measureText(' ', style), 'measured space width') : glyphEm(' ', batang) * style.fontSizePt;
      const tabStop = Math.max(style.fontSizePt / 10, space * 4);
      for (const glyph of graphemes(line)) {
        if (glyph === '\t') width = (Math.floor(width / tabStop) + 1) * tabStop;
        else width += options.measureText ? nonnegative(options.measureText(glyph, style), 'measured glyph width') : glyphEm(glyph, batang) * style.fontSizePt;
      }
    }
    maximum = Math.max(maximum, width);
  }
  return maximum;
}

/** Keeps Latin words together; CJK and pictographic graphemes can wrap individually. */
function tokens(line: string): string[] {
  const result: string[] = []; let word = '';
  const flush = () => { if (word) result.push(word); word = ''; };
  for (const glyph of graphemes(line)) {
    if (/^[ \t]+$/.test(glyph) || wide.test(glyph)) { flush(); result.push(glyph); }
    else word += glyph;
  }
  flush(); return result;
}

/** Estimate height using the actual available width, without percentage shrinkage. */
export function estimateTextHeight(text: string, options: TextMetricsOptions): TextHeightEstimate {
  const style = styleFor(options);
  if (!Number.isFinite(options.widthPt) || options.widthPt <= 0) throw new Error('Invalid text width.');
  const padding = nonnegative(options.paddingPt ?? 8, 'vertical padding');
  // Reserve both cell insets plus a small merged-column/print rounding allowance.
  const horizontalPadding = nonnegative(options.horizontalPaddingPt ?? 10, 'horizontal padding');
  // Native Excel checks give 17.4 pt per line for the 14 pt Batang body font.
  // Smaller table fonts have different hinting; retain their conservative pitch.
  const multiplier = options.lineHeightMultiplier ?? (isBatang(style.fontName) && style.fontSizePt === 14 ? 1.25 : 1.38);
  if (!Number.isFinite(multiplier) || multiplier <= 0) throw new Error('Invalid line height multiplier.');
  const available = Math.max(style.fontSizePt / 10, options.widthPt - horizontalPadding);
  const cache = new Map<string, number>();
  const width = (value: string) => {
    let measured = cache.get(value);
    if (measured === undefined) { measured = measureTextWidth(value, options); cache.set(value, measured); }
    return measured;
  };
  const tabStop = Math.max(style.fontSizePt / 10, width(' ') * 4);
  // Without an external shaping engine, advances are additive. Cache each token
  // and add it once instead of re-segmenting every growing line prefix.
  const advance = (value: string, at: number): number => {
    if (!value) return 0;
    if (!value.includes('\t')) return width(value);
    let end = at;
    for (const glyph of graphemes(value)) {
      end = glyph === '\t' ? (Math.floor(end / tabStop) + 1) * tabStop : end + width(glyph);
    }
    return end - at;
  };
  let lineCount = 0, maxLineWidthPt = 0;
  for (const physicalLine of text.split(/\r\n|\r|\n/)) {
    let current = '', pending = '', currentWidth = 0;
    const finish = () => { lineCount++; maxLineWidthPt = Math.max(maxLineWidthPt, currentWidth); current = ''; currentWidth = 0; };
    for (const token of tokens(physicalLine)) {
      if (/^[ \t]+$/.test(token)) { pending += token; continue; }
      const candidate = current + pending + token;
      const afterSpaces = currentWidth + advance(pending, currentWidth);
      const candidateWidth = options.measureText ? width(candidate) : afterSpaces + advance(token, afterSpaces);
      if (candidateWidth <= available) { current = candidate; currentWidth = candidateWidth; pending = ''; continue; }
      if (current) { finish(); pending = ''; }
      const fresh = pending + token; pending = '';
      const freshWidth = width(fresh);
      if (freshWidth <= available) { current = fresh; currentWidth = freshWidth; continue; }
      // A long unbroken word is split only at grapheme boundaries.
      for (const glyph of graphemes(fresh)) {
        let appended = options.measureText ? width(current + glyph) : currentWidth + advance(glyph, currentWidth);
        if (current && appended > available) { finish(); appended = width(glyph); }
        current += glyph;
        currentWidth = appended;
      }
    }
    // Trailing spaces don't add a spurious wrapped line. Blank explicit lines count.
    finish();
  }
  const profile = options.measureText ? 'custom' : isBatang(style.fontName) ? 'batang-advance/1' : 'generic-approximation/1';
  return {
    heightPt: Math.max(style.fontSizePt + padding, lineCount * style.fontSizePt * multiplier + padding),
    lineCount, contentWidthPt: available, maxLineWidthPt, profile,
    warnings: profile === 'generic-approximation/1' ? ['Text widths for this font use generic estimates; provide a host measurer for font-specific results.'] : [],
  };
}
