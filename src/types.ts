/** Parser-independent document input. Measurements are points; source table coordinates are zero based. */
export interface SourceStyle {
  fontName?: string;
  fontSizePt?: number;
  bold?: boolean;
  align?: string;
  marginLeftPt?: number;
  marginRightPt?: number;
  indentPt?: number;
  [key: string]: unknown;
}

export interface SourceParagraph {
  id?: string;
  type?: string;
  text?: string;
  style?: SourceStyle;
  sectionIndex?: number;
  sourcePage?: number;
  sourceBboxPt?: number[];
  pageBreak?: boolean;
  /** Display-only numbering, kept separate from canonical text. */
  displayPrefix?: string;
  [key: string]: unknown;
}

export interface SourceTableCell {
  row: number;
  col: number;
  rowSpan?: number;
  colSpan?: number;
  paragraphs?: SourceParagraph[];
  nestedTables?: SourceBlock[];
  text?: string;
  style?: SourceStyle;
  /** Internal fallback, assigned only to a deep copy of the input. */
  _layoutParagraph?: SourceParagraph;
  [key: string]: unknown;
}

export interface SourceTableData {
  rows?: number;
  cols?: number;
  cells?: SourceTableCell[];
  columnWidthsPt?: number[];
  widthPt?: number;
  position?: {horzAlign?: string; [key: string]: unknown};
  [key: string]: unknown;
}

/** A paragraph or table. Tables may be wrapped in `table` or expose their fields directly. */
export interface SourceBlock extends SourceParagraph, SourceTableData {
  table?: SourceTableData;
}

export interface DocumentSource {
  title?: string;
  format?: string;
  /** Also accepts metadata under `source` for compatibility with parser adapters. */
  source?: {title?: string; format?: string; [key: string]: unknown};
  sections?: Array<{page?: {widthPt?: number; heightPt?: number; marginsPt?: {left?: number; right?: number; top?: number; bottom?: number}}; [key: string]: unknown}>;
  blocks?: SourceBlock[];
  auxiliaryTables?: SourceBlock[];
  additionalParagraphs?: SourceParagraph[];
  excludedParagraphs?: SourceParagraph[];
  sourceObjects?: Array<{kind?: string; [key: string]: unknown}>;
  stats?: {sourceObjects?: number; [key: string]: unknown};
  warnings?: string[];
  [key: string]: unknown;
}

export interface LayoutOptions {
  widthPt?: number;
  /** Content columns, clamped to 8–200. One additional gutter column is used. */
  maxColumns?: number;
  fontName?: string;
  normalizePdfAlignment?: boolean;
  /** Conservative HWP/HWPX continuation alignment; canonical text is unchanged. */
  normalizeContinuationIndent?: boolean;
  /** Reflow verified PDF physical line/page breaks, retaining canonical source units. */
  normalizePdfFlow?: boolean;
  /** Optional target-font advance measurement, in points. */
  measureText?: (text: string, font: {fontName: string; fontSizePt: number; bold: boolean}) => number;
  /** Extra space after each text block, in points. */
  paragraphPaddingPt?: number;
  /** Override the font profile's line pitch when a target renderer is calibrated. */
  lineHeightMultiplier?: number;
}

export interface SourcePart {id: string; text: string; start?: number; end?: number}
/** Offset is a UTF-16 code-unit index into the unmodified body_text. */
export interface DisplayInsertion {offset: number; text: string}
/** Presentation-only edit. Offsets refer to the original UTF-16 body_text. */
export interface DisplayEdit {offset: number; deleteCount: number; text: string}

export interface LayoutUnit {
  unit_id: string;
  ordinal: number;
  kind: string;
  area: string;
  chapter: string;
  section: string;
  article: string;
  paragraph: string;
  item: string;
  body_text: string;
  content_sha256: string;
  source_sheet: number;
  source_cell: string;
  source_range: string;
  sourceParts: SourcePart[];
  table_id: string;
  parent_table_id: string;
  displayPrefix: string;
  displayInsertions: DisplayInsertion[];
  displayEdits?: DisplayEdit[];
  continuationOf?: string;
}

export type BorderSide = 'left' | 'right' | 'top' | 'bottom';
export interface StyleColor {type: string; value: string; tint: number}
export interface StyleBorder {style: string | null; color: StyleColor | null}
export interface StyleProperties {
  font: {name: string; size: number; bold: boolean; italic: boolean; color: StyleColor};
  alignment: {horizontal: string; vertical: string; wrapText: boolean; indent: number; textRotation: number};
  fill: {type: string | null; color: StyleColor};
  borders: Record<BorderSide, StyleBorder>;
  numberFormat: string;
}
export interface StyleRecord {style_id: number; properties_json: string}
export interface StyleDefinition {properties_json: string | StyleProperties}

/** Sparse anchor/perimeter record: row, column, kind, value, formula, style ID, unit ID. */
export type CellRecord = [row: number, column: number, type: 'text' | 'blank', value: null, formula: null, styleId: number, unitId: string | null];
export type BlankRun = [row: number, firstColumn: number, lastColumn: number, type: 'blank', styleId: number];
export interface LayoutRow {sheet_id: number; row_no: number; height_pt: number; attributes_json: string}
export interface LayoutColumn {sheet_id: number; ordinal: number; min_col: number; max_col: number; width: number; attributes_json: string}
export interface LayoutMerge {sheet_id: number; ordinal: number; range_ref: string}
export interface LayoutSetting {sheet_id: number; ordinal: number; tag: string; xml_text: string}
export interface LayoutSheet {
  sheet_id: number; name: string; ordinal: number;
  max_row: number; max_col: number; part_name: string; root_attributes: string;
  cell_records: CellRecord[]; blank_runs: BlankRun[];
  rows: LayoutRow[]; columns: LayoutColumn[]; merges: LayoutMerge[]; settings: LayoutSetting[];
}
export interface LayoutTable {id: string; parentTableId: string; rows: number; cols: number; sourceCells: number; startRow: number; endRow: number; nestedTables: number}
export interface FlattenedTable {id: string; reason: string; parentTableId?:string}
export interface AlignmentChange {
  id: string | null; location: string; sourcePage: number | null; kind: string;
  from: string; to: 'left'; reason: 'numbered-pdf-body' | 'full-width-pdf-body'; sourceBboxPt: number[] | null;
}
export interface AlignmentNormalization {ruleVersion: string | null; changes: AlignmentChange[]}
export interface LayoutMetrics {
  sourceParagraphs: number; coveredParagraphs: number; sourceCharacters: number;
  units: number; tables: number; sourceTables: number; nestedTables: number; flattenedTables: number;
  displayPrefixUnits: number; alignmentCorrections: number;
  nonTextObjects: number | null; pictureObjects: number | null;
  rows: number; columns: number; merges: number; styles: number;
  sourceTextExact: boolean; nonOverlapping: boolean; maxRowHeightPt: number;
  /** Heights are approximations; merged-cell autofit and hanging indentation are not resolved. */
  estimatedHeights: boolean; imagesRendered: boolean;
  indentationCorrections?: number;
  /** Number of safe body paragraphs measured by native Excel in the latest calibration batch. */
  paragraphHeightCalibrations?: number;
  paragraphHeightCalibrationSkipped?: number;
}
export interface LayoutResult {
  format: 'doc2excel-layout/1' | 'doc2excel-layout/2' | 'doc2excel-layout/3'; engine: string;
  presentation_flow?: PresentationFlow;
  /** Logical selection only: cell layout and canonical text remain unchanged. */
  selection_groups?: SelectionGroup[];
  units: LayoutUnit[]; cells: CellRecord[]; rows: LayoutRow[]; columns: LayoutColumn[];
  merges: LayoutMerge[]; settings: LayoutSetting[]; styles: StyleRecord[];
  max_row: number; max_col: number; sheet: LayoutSheet;
  compatibility_parts: Array<{path: string; xml_text: string}>;
  alignmentNormalization: AlignmentNormalization;
  tables: LayoutTable[]; flattenedTables: FlattenedTable[];
  warnings: string[]; sourceWarnings: string[]; metrics: LayoutMetrics;
}

/** Hidden source fragments remain addressable; visible leaders compose their text. */
export interface PresentationFlow {
  groups: Array<{leader_unit_id:string; members:Array<{unit_id:string; separator:''|' '}>}>;
  hidden_units: Array<{unit_id:string; reason:'page-footer'|'joined-continuation'}>;
}

export interface SelectionGroup {
  group_id:string;
  kind:'table';
  anchor_unit_id:string;
  unit_ids:string[];
  table_ids:string[];
  title_unit_ids:string[];
}
