import { buildLayout } from './layout.ts';
import { renderXlsx } from './xlsx.ts';
import type { DocumentSource, LayoutOptions } from './types.ts';

export { buildLayout, columnName, makeStylesXml } from './layout.ts';
export { renderXlsx } from './xlsx.ts';
export type { XlsxOptions } from './xlsx.ts';
export type * from './types.ts';

/** Convert already-parsed document data. Source files are not parsed here. */
export function convertDocument(document: DocumentSource, options: LayoutOptions = {}) {
  const layout = buildLayout(document, options);
  return { layout, xlsx: renderXlsx(layout) };
}
