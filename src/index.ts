import { buildLayout } from './layout.ts';
import { renderXlsx } from './xlsx.ts';
import type { DocumentSource, LayoutOptions } from './types.ts';

export { buildLayout, columnName, makeStylesXml } from './layout.ts';
export { renderXlsx } from './xlsx.ts';
export type { XlsxOptions } from './xlsx.ts';
export { getDisplayText } from './display-text.ts';
export { resolvePresentationTexts } from './presentation-flow.ts';
export { buildSelectionGroups } from './selection-groups.ts';
export { applyMeasuredParagraphHeights } from './paragraph-height-calibration.ts';
export type { ParagraphHeightMeasurement, ParagraphHeightSkipReason, ParagraphHeightCalibrationReport } from './paragraph-height-calibration.ts';
export { estimateTextHeight, measureTextWidth } from './text-metrics.ts';
export type { TextMeasure, TextMeasureStyle } from './text-metrics.ts';
export type * from './types.ts';

/** Convert already-parsed document data. Source files are not parsed here. */
export function convertDocument(document: DocumentSource, options: LayoutOptions = {}) {
  const layout = buildLayout(document, options);
  return { layout, xlsx: renderXlsx(layout) };
}
