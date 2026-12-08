import {createHash} from 'node:crypto';
import {resolvePresentationTexts} from './presentation-flow.ts';
import type {LayoutResult, LayoutRow, LayoutUnit, StyleProperties} from './types.ts';

/** Measurements must come from a native Excel probe containing the resolved display text. */
export interface ParagraphHeightMeasurement {
  unit_id:string;
  source_range:string;
  textSha256:string;
  fontName:string;
  fontSizePt:number;
  bold:boolean;
  italic?:boolean;
  rangeWidthPt:number;
  probeWidthPt:number;
  autoFitHeightPt:number;
}
export type ParagraphHeightSkipReason = 'table-unit'|'table-title'|'table-row'|'hidden-unit'|'hidden-row'|
  'multi-row-unit'|'not-exact-merge'|'shared-row'|'non-body-style';
export interface ParagraphHeightCalibrationReport {
  requested:number;
  calibrated:number;
  changed:number;
  shrunk:number;
  grown:number;
  paddingPt:number;
  applied:Array<{unit_id:string;source_range:string;row:number;oldHeightPt:number;newHeightPt:number;autoFitHeightPt:number}>;
  skipped:Array<{unit_id:string;source_range:string;reason:ParagraphHeightSkipReason}>;
}
interface Bounds {firstColumn:number;lastColumn:number;firstRow:number;lastRow:number}

const hash=(text:string):string=>createHash('sha256').update(text,'utf8').digest('hex');
const positive=(value:unknown):value is number=>typeof value==='number'&&Number.isFinite(value)&&value>0;
const column=(letters:string):number=>[...letters].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
function bounds(value:string):Bounds {
  const m=/^([A-Z]+)([1-9]\d*)(?::([A-Z]+)([1-9]\d*))?$/.exec(value);
  if(!m)throw new Error('Invalid paragraph source range: '+value);
  const result={firstColumn:column(m[1]),firstRow:Number(m[2]),lastColumn:column(m[3]||m[1]),lastRow:Number(m[4]||m[2])};
  if(result.firstColumn>result.lastColumn||result.firstRow>result.lastRow||result.lastColumn>16384||result.lastRow>1048576)
    throw new Error('Invalid paragraph source range bounds: '+value);
  return result;
}
function attributes(row:LayoutRow):Record<string,unknown> {
  const value:unknown=JSON.parse(row.attributes_json);
  if(!value||typeof value!=='object'||Array.isArray(value))throw new Error('Invalid row attributes.');
  return value as Record<string,unknown>;
}
function hidden(row:LayoutRow):boolean {
  const value=attributes(row).hidden;
  return value===true||String(value)==='1'||String(value).toLowerCase()==='true';
}
function setHeight(row:LayoutRow,height:number):void {
  const value=attributes(row);
  value.ht=String(height);value.customHeight='1';
  row.height_pt=height;row.attributes_json=JSON.stringify(value);
}

/**
 * Apply actual Excel autofit measurements to isolated body paragraphs only.
 * Invalid/stale measurements reject the batch. Structurally unsafe paragraphs
 * are explicitly skipped. Canonical units, selection and table geometry are untouched.
 */
export function applyMeasuredParagraphHeights(
  layout:LayoutResult,measurements:readonly ParagraphHeightMeasurement[],paddingPt=8,
):{layout:LayoutResult;report:ParagraphHeightCalibrationReport} {
  if(typeof paddingPt!=='number'||!Number.isFinite(paddingPt)||paddingPt<0||paddingPt>=400)
    throw new Error('Paragraph padding must be finite and non-negative below 400 points.');
  const result=structuredClone(layout);
  const report:ParagraphHeightCalibrationReport={requested:measurements.length,calibrated:0,changed:0,shrunk:0,grown:0,paddingPt,applied:[],skipped:[]};
  const units=new Map(layout.units.map(unit=>[unit.unit_id,unit]));
  if(units.size!==layout.units.length)throw new Error('Duplicate canonical unit IDs.');
  const display=resolvePresentationTexts(layout);
  const hiddenUnits=new Set(layout.presentation_flow?.hidden_units.map(value=>value.unit_id)||[]);
  const tableTitles=new Set(layout.selection_groups?.flatMap(group=>group.title_unit_ids)||[]);
  const styles=new Map(layout.styles.map(style=>[style.style_id,JSON.parse(style.properties_json) as StyleProperties]));
  if(styles.size!==layout.styles.length)throw new Error('Duplicate layout style IDs.');
  const measured=new Set<string>();
  const unitBounds=new Map(layout.units.map(unit=>[unit.unit_id,bounds(unit.source_range)]));
  const originalRows=new Map(layout.rows.map(row=>[row.row_no,row]));
  if(originalRows.size!==layout.rows.length)throw new Error('Duplicate layout rows.');
  const sheetRows=new Map(layout.sheet.rows.map(row=>[row.row_no,row]));
  if(sheetRows.size!==layout.sheet.rows.length)throw new Error('Duplicate sheet rows.');
  const updatedRows=new Map(result.rows.map(row=>[row.row_no,row]));
  const updatedSheetRows=new Map(result.sheet.rows.map(row=>[row.row_no,row]));
  const skip=(unit:LayoutUnit,reason:ParagraphHeightSkipReason):void=>{report.skipped.push({unit_id:unit.unit_id,source_range:unit.source_range,reason});};

  for(const measurement of measurements){
    const unit=units.get(measurement.unit_id);
    if(!unit)throw new Error('Measured unit does not exist: '+measurement.unit_id);
    if(measured.has(unit.unit_id))throw new Error('Duplicate measurement: '+unit.unit_id);
    measured.add(unit.unit_id);
    if(measurement.source_range!==unit.source_range)throw new Error('Stale measured source range: '+unit.unit_id);
    if(!/^[a-f0-9]{64}$/.test(measurement.textSha256)||measurement.textSha256!==hash(display.get(unit.unit_id)!))
      throw new Error('Measured display text checksum mismatch: '+unit.unit_id);
    const anchors=layout.cells.filter(cell=>cell[2]==='text'&&cell[6]===unit.unit_id);
    if(anchors.length!==1)throw new Error('Expected one paragraph text anchor: '+unit.unit_id);
    const anchor=anchors[0],style=styles.get(anchor[5]);
    if(!style?.font||!style.alignment)throw new Error('Paragraph font/alignment style is missing: '+unit.unit_id);
    if(measurement.fontName!==style.font.name||measurement.fontSizePt!==style.font.size||measurement.bold!==style.font.bold||
      (measurement.italic!==undefined&&measurement.italic!==style.font.italic))
      throw new Error('Measured paragraph font mismatch: '+unit.unit_id);
    if(!positive(measurement.rangeWidthPt)||!positive(measurement.probeWidthPt)||
      measurement.probeWidthPt>measurement.rangeWidthPt||measurement.rangeWidthPt-measurement.probeWidthPt>0.75+1e-9)
      throw new Error('Probe width must equal the paragraph width or be at most 0.75 points narrower: '+unit.unit_id);
    if(!positive(measurement.autoFitHeightPt)||measurement.autoFitHeightPt>=400||measurement.autoFitHeightPt+paddingPt>=400)
      throw new Error('Measured paragraph height including padding must be positive and below 400 points: '+unit.unit_id);
    const range=unitBounds.get(unit.unit_id)!;
    if(unit.source_sheet!==layout.sheet.sheet_id||anchor[0]!==range.firstRow||anchor[1]!==range.firstColumn)
      throw new Error('Measured unit anchor/sheet does not match its range: '+unit.unit_id);
    if(unit.table_id||unit.parent_table_id){skip(unit,'table-unit');continue;}
    if(tableTitles.has(unit.unit_id)){skip(unit,'table-title');continue;}
    if(hiddenUnits.has(unit.unit_id)){skip(unit,'hidden-unit');continue;}
    if(range.firstRow!==range.lastRow){skip(unit,'multi-row-unit');continue;}
    const row=originalRows.get(range.firstRow),sheetRow=sheetRows.get(range.firstRow);
    if(!row||!sheetRow||row.sheet_id!==layout.sheet.sheet_id||sheetRow.sheet_id!==layout.sheet.sheet_id||row.height_pt!==sheetRow.height_pt)
      throw new Error('Missing or inconsistent paragraph row: '+unit.unit_id);
    if(hidden(row)||hidden(sheetRow)){skip(unit,'hidden-row');continue;}
    if(!layout.merges.some(merge=>merge.sheet_id===unit.source_sheet&&merge.range_ref===unit.source_range)||
      !layout.sheet.merges.some(merge=>merge.sheet_id===unit.source_sheet&&merge.range_ref===unit.source_range)){
      skip(unit,'not-exact-merge');continue;
    }
    if(layout.tables.some(table=>table.startRow<=range.firstRow&&range.firstRow<=table.endRow)){skip(unit,'table-row');continue;}
    if(layout.units.some(other=>other.unit_id!==unit.unit_id&&other.source_sheet===unit.source_sheet&&
      unitBounds.get(other.unit_id)!.firstRow<=range.firstRow&&range.firstRow<=unitBounds.get(other.unit_id)!.lastRow)){
      skip(unit,'shared-row');continue;
    }
    const a=style.alignment;
    if(style.font.size!==14||style.font.bold||style.font.italic||a.horizontal!=='left'||a.indent!==0||a.textRotation!==0||!a.wrapText){
      skip(unit,'non-body-style');continue;
    }
    if(!positive(row.height_pt))throw new Error('Original visible paragraph height is invalid: '+unit.unit_id);
    const height=Math.round((measurement.autoFitHeightPt+paddingPt)*1000)/1000;
    setHeight(updatedRows.get(range.firstRow)!,height);
    setHeight(updatedSheetRows.get(range.firstRow)!,height);
    report.applied.push({unit_id:unit.unit_id,source_range:unit.source_range,row:range.firstRow,oldHeightPt:row.height_pt,newHeightPt:height,autoFitHeightPt:measurement.autoFitHeightPt});
    report.calibrated++;
    if(height!==row.height_pt){report.changed++;if(height<row.height_pt)report.shrunk++;else report.grown++;}
  }
  result.metrics.estimatedHeights=true;
  result.metrics.paragraphHeightCalibrations=report.calibrated;
  result.metrics.paragraphHeightCalibrationSkipped=report.skipped.length;
  result.metrics.maxRowHeightPt=result.rows.reduce((maximum,row)=>Math.max(maximum,row.height_pt),0);
  return {layout:result,report};
}
