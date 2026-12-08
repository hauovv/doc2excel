import test from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {buildLayout} from '../src/layout.ts';
import {resolvePresentationTexts} from '../src/presentation-flow.ts';
import {applyMeasuredParagraphHeights} from '../src/paragraph-height-calibration.ts';
import type {ParagraphHeightMeasurement} from '../src/paragraph-height-calibration.ts';
import type {LayoutResult,SourceBlock,StyleProperties} from '../src/types.ts';

const hash=(text:string)=>createHash('sha256').update(text,'utf8').digest('hex');
const p=(id:string,text:string):SourceBlock=>({id,type:'paragraph',text,style:{align:'left',bold:false}});
function fixture():LayoutResult {
  return buildLayout({title:'합성 높이 시험',format:'hwp',blocks:[p('a','제1조(목적) 문서 높이 보정을 위한 첫 번째 합성 항목이다.'),p('b','① 다른 항목은 독립된 줄로 표시한다.'),
    {...p('grid-cut','1. 별도 들여쓰기는 문서 열 경계를 만든다.'),style:{align:'left',marginLeftPt:18}}]});
}
function measurement(layout:LayoutResult,id='a',height=17.4):ParagraphHeightMeasurement {
  const unit=layout.units.find(u=>u.unit_id===id)!;
  const anchor=layout.cells.find(c=>c[2]==='text'&&c[6]===id)!;
  const style:StyleProperties=JSON.parse(layout.styles.find(s=>s.style_id===anchor[5])!.properties_json);
  return {unit_id:id,source_range:unit.source_range,textSha256:hash(resolvePresentationTexts(layout).get(id)!),
    fontName:style.font.name,fontSizePt:style.font.size,bold:style.font.bold,italic:style.font.italic,
    rangeWidthPt:500,probeWidthPt:499.5,autoFitHeightPt:height};
}
function unitRow(layout:LayoutResult,id:string):number {
  return Number(layout.units.find(u=>u.unit_id===id)!.source_range.match(/\d+/)![0]);
}
function height(layout:LayoutResult,id:string):number {return layout.rows.find(r=>r.row_no===unitRow(layout,id))!.height_pt;}
function setHeight(layout:LayoutResult,id:string,value:number):void {
  const number=unitRow(layout,id);
  for(const rows of [layout.rows,layout.sheet.rows]){
    const row=rows.find(r=>r.row_no===number)!;
    row.height_pt=value;row.attributes_json=JSON.stringify({...JSON.parse(row.attributes_json),ht:String(value)});
  }
}
function mutateStyle(layout:LayoutResult,id:string,mutate:(style:StyleProperties)=>void):void {
  const anchor=layout.cells.find(c=>c[2]==='text'&&c[6]===id)!;
  const record=layout.styles.find(s=>s.style_id===anchor[5])!;
  const style:StyleProperties=JSON.parse(record.properties_json);mutate(style);record.properties_json=JSON.stringify(style);
}

test('actual autofit shrinks and grows body rows with the same eight-point padding',()=>{
  const source=fixture();setHeight(source,'a',43);setHeight(source,'b',20);source.metrics.estimatedHeights=false;
  const before=structuredClone(source),measurements=[measurement(source,'a',17.4),measurement(source,'b',35)];
  const originalMeasurements=structuredClone(measurements);
  const {layout,report}=applyMeasuredParagraphHeights(source,measurements);
  assert.deepEqual(source,before);assert.deepEqual(measurements,originalMeasurements);
  assert.equal(height(layout,'a'),25.4);assert.equal(height(layout,'b'),43);
  assert.equal(report.calibrated,2);assert.equal(report.shrunk,1);assert.equal(report.grown,1);assert.equal(report.changed,2);
  for(const id of ['a','b']){
    const row=layout.rows.find(r=>r.row_no===unitRow(layout,id))!,sheetRow=layout.sheet.rows.find(r=>r.row_no===row.row_no)!;
    assert.equal(Number(JSON.parse(row.attributes_json).ht),row.height_pt);
    assert.equal(Number(JSON.parse(sheetRow.attributes_json).ht),row.height_pt);
    assert.equal(sheetRow.height_pt,row.height_pt);assert.equal(JSON.parse(row.attributes_json).customHeight,'1');
  }
  assert.deepEqual(layout.units,source.units);assert.deepEqual(layout.styles,source.styles);
  assert.deepEqual(layout.cells,source.cells);assert.deepEqual(layout.columns,source.columns);
  assert.deepEqual(layout.merges,source.merges);assert.deepEqual(layout.tables,source.tables);
  assert.deepEqual(layout.selection_groups,source.selection_groups);assert.deepEqual(layout.presentation_flow,source.presentation_flow);
  assert.equal(layout.metrics.estimatedHeights,true);assert.equal(layout.metrics.paragraphHeightCalibrations,2);
  assert.equal(layout.metrics.maxRowHeightPt,Math.max(...layout.rows.map(r=>r.height_pt)));
});

test('font identity, display checksum, source range and unique unit identity reject stale measurements',()=>{
  const layout=fixture(),base=measurement(layout),before=structuredClone(layout);
  const invalid:Array<[Partial<ParagraphHeightMeasurement>,RegExp]>=[
    [{unit_id:'missing'},/does not exist/],[{source_range:'B900:C900'},/source range/],
    [{textSha256:'0'.repeat(64)},/checksum/],[{textSha256:base.textSha256.toUpperCase()},/checksum/],
    [{fontName:'Different'},/font mismatch/],[{fontSizePt:11},/font mismatch/],[{bold:true},/font mismatch/],[{italic:true},/font mismatch/],
  ];
  for(const [change,error]of invalid)assert.throws(()=>applyMeasuredParagraphHeights(layout,[{...base,...change}]),error);
  assert.throws(()=>applyMeasuredParagraphHeights(layout,[base,base]),/Duplicate measurement/);
  assert.deepEqual(layout,before);
});

test('probe width accepts equal or at most 0.75-point narrower and rejects wider or non-finite probes',()=>{
  const layout=fixture(),base=measurement(layout);
  for(const probeWidthPt of [500,499.75,499.25])assert.equal(applyMeasuredParagraphHeights(layout,[{...base,probeWidthPt}]).report.calibrated,1);
  for(const probeWidthPt of [500.001,499.249,0,-1,NaN,Infinity])assert.throws(()=>applyMeasuredParagraphHeights(layout,[{...base,probeWidthPt}]),/Probe width/);
  for(const rangeWidthPt of [0,-1,NaN,Infinity])assert.throws(()=>applyMeasuredParagraphHeights(layout,[{...base,rangeWidthPt}]),/Probe width/);
});

test('heights and padding are bounded and shrinking never falls back to the old estimate',()=>{
  const layout=fixture(),base=measurement(layout);setHeight(layout,'a',100);
  assert.equal(height(applyMeasuredParagraphHeights(layout,[base]).layout,'a'),25.4);
  assert.equal(height(applyMeasuredParagraphHeights(layout,[base],10).layout,'a'),27.4);
  for(const autoFitHeightPt of [0,-1,NaN,Infinity,400,392])assert.throws(()=>applyMeasuredParagraphHeights(layout,[{...base,autoFitHeightPt}]),/height/);
  for(const padding of [-1,NaN,Infinity,400])assert.throws(()=>applyMeasuredParagraphHeights(layout,[base],padding),/padding/);
});

test('flow leader checksum covers composed display text; hidden continuation is explicitly skipped',()=>{
  const layout=fixture(),a=layout.units[0],b=layout.units[1];
  layout.presentation_flow={groups:[{leader_unit_id:a.unit_id,members:[{unit_id:b.unit_id,separator:' '}]}],hidden_units:[{unit_id:b.unit_id,reason:'joined-continuation'}]};
  for(const rows of [layout.rows,layout.sheet.rows]){
    const row=rows.find(r=>r.row_no===unitRow(layout,'b'))!;
    row.attributes_json=JSON.stringify({...JSON.parse(row.attributes_json),hidden:'1'});
  }
  const leader=measurement(layout,'a'),member=measurement(layout,'b');
  assert.notEqual(leader.textSha256,hash(a.body_text));
  assert.throws(()=>applyMeasuredParagraphHeights(layout,[{...leader,textSha256:hash(a.body_text)}]),/checksum/);
  const result=applyMeasuredParagraphHeights(layout,[leader,member]);
  assert.equal(result.report.calibrated,1);assert.deepEqual(result.report.skipped.map(x=>x.reason),['hidden-unit']);
  assert.deepEqual(result.layout.units,layout.units);assert.deepEqual(result.layout.presentation_flow,layout.presentation_flow);
  assert.equal(height(result.layout,'b'),height(layout,'b'));
});

test('tables and associated caption rows retain all geometry even when smaller heights are measured',()=>{
  const input:SourceBlock[]=[p('caption','[별표 1] 시험 기준'),{id:'table',type:'table',table:{rows:1,cols:2,columnWidthsPt:[100,100],cells:[
    {row:0,col:0,paragraphs:[p('left','항목')]},{row:0,col:1,paragraphs:[p('right','내용')]},
  ]}},p('after','제2조(별도) 이 본문은 보정할 수 있다.')];
  const layout=buildLayout({title:'시험',format:'hwp',blocks:input}),before=structuredClone(layout);
  const ids=layout.units.map(u=>u.unit_id),measurements=ids.map(id=>measurement(layout,id));
  const result=applyMeasuredParagraphHeights(layout,measurements);
  assert.deepEqual(layout,before);assert.equal(result.report.calibrated,1);
  assert.deepEqual(result.report.skipped.map(x=>x.reason),['table-title','table-unit','table-unit']);
  assert.deepEqual(result.layout.tables,layout.tables);assert.deepEqual(result.layout.selection_groups,layout.selection_groups);
  for(const table of layout.tables)for(let row=table.startRow;row<=table.endRow;row++)
    assert.deepEqual(result.layout.rows.find(r=>r.row_no===row),layout.rows.find(r=>r.row_no===row));
});

test('multirow, unmerged, table-overlap and shared-row paragraphs are skipped with reasons',()=>{
  const multi=fixture(),unit=multi.units[0],row=unitRow(multi,'a');
  unit.source_range=unit.source_range.replace(/:[A-Z]+\d+$/,':C'+(row+1));
  assert.equal(applyMeasuredParagraphHeights(multi,[measurement(multi)]).report.skipped[0].reason,'multi-row-unit');
  const unmerged=fixture();unmerged.merges=[];unmerged.sheet.merges=[];
  assert.equal(applyMeasuredParagraphHeights(unmerged,[measurement(unmerged)]).report.skipped[0].reason,'not-exact-merge');
  const tableOverlap=fixture(),tableRow=unitRow(tableOverlap,'a');
  tableOverlap.tables=[{id:'protected',parentTableId:'',rows:1,cols:1,sourceCells:1,startRow:tableRow,endRow:tableRow,nestedTables:0}];
  assert.equal(applyMeasuredParagraphHeights(tableOverlap,[measurement(tableOverlap)]).report.skipped[0].reason,'table-row');
  const shared=fixture(),sharedRow=unitRow(shared,'a');shared.units[1].source_range='A'+sharedRow+':A'+sharedRow;
  assert.equal(applyMeasuredParagraphHeights(shared,[measurement(shared)]).report.skipped[0].reason,'shared-row');
});

test('centered, bold, italic, indented, rotated and different-size text is not calibrated',()=>{
  const mutations:Array<(s:StyleProperties)=>void>=[s=>{s.font.bold=true;},s=>{s.font.italic=true;},s=>{s.font.size=15;},
    s=>{s.alignment.horizontal='center';},s=>{s.alignment.horizontal='justify';},s=>{s.alignment.indent=1;},s=>{s.alignment.textRotation=90;},s=>{s.alignment.wrapText=false;}];
  for(const mutate of mutations){
    const layout=fixture();mutateStyle(layout,'a',mutate);
    const result=applyMeasuredParagraphHeights(layout,[measurement(layout)]);
    assert.equal(result.report.calibrated,0);assert.equal(result.report.skipped[0].reason,'non-body-style');
    assert.deepEqual(result.layout.rows,layout.rows);
  }
});

test('explicitly hidden rows without flow metadata are skipped and input remains unchanged',()=>{
  const layout=fixture();delete layout.presentation_flow;
  for(const rows of [layout.rows,layout.sheet.rows]){
    const row=rows.find(r=>r.row_no===unitRow(layout,'a'))!;
    row.attributes_json=JSON.stringify({...JSON.parse(row.attributes_json),hidden:'1'});
  }
  const before=structuredClone(layout),result=applyMeasuredParagraphHeights(layout,[measurement(layout)]);
  assert.equal(result.report.skipped[0].reason,'hidden-row');assert.deepEqual(layout,before);
});

test('a late invalid measurement rejects the batch without applying earlier valid changes',()=>{
  const layout=fixture(),before=structuredClone(layout);
  assert.throws(()=>applyMeasuredParagraphHeights(layout,[measurement(layout,'a'),{...measurement(layout,'b'),fontName:'wrong'}]),/font mismatch/);
  assert.deepEqual(layout,before);
});

test('missing or inconsistent mirrored rows are rejected rather than silently changing one representation',()=>{
  const layout=fixture();layout.sheet.rows=structuredClone(layout.sheet.rows);
  layout.sheet.rows.find(r=>r.row_no===unitRow(layout,'a'))!.height_pt=999;
  assert.throws(()=>applyMeasuredParagraphHeights(layout,[measurement(layout)]),/inconsistent paragraph row/);
});
