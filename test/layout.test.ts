import test from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {buildLayout} from '../src/layout.ts';
import {normalizePdfAlignment} from '../src/pdf-alignment.ts';
import type {DocumentSource, LayoutResult, SourceBlock, SourceParagraph, SourceStyle, StyleProperties} from '../src/types.ts';

const paragraph=(id:string,text:string,style:SourceStyle={}):SourceParagraph=>({id,type:'paragraph',text,style});
const document=(blocks:SourceBlock[],meta:Partial<DocumentSource>={}):DocumentSource=>({
  title:'합성 시험 문서',
  sections:[{page:{widthPt:595.28,marginsPt:{left:42.51,right:42.51}}}],
  blocks,
  ...meta,
});

function freezeDeep<T>(value:T):T{
  if(value&&typeof value==='object'){
    Object.freeze(value);
    for(const child of Object.values(value as Record<string,unknown>))freezeDeep(child);
  }
  return value;
}

function styleForUnit(layout:LayoutResult,id:string):StyleProperties{
  const cell=layout.cells.find(cell=>cell[6]===id);
  assert(cell,'Missing cell for '+id);
  const style=layout.styles.find(style=>style.style_id===cell[5]);
  assert(style,'Missing style for '+id);
  return JSON.parse(style.properties_json) as StyleProperties;
}

test('preserves frozen source paragraphs, stable identifiers and exact canonical text',()=>{
  const source=freezeDeep(document([
    paragraph('title','합성 시험 문서',{align:'center'}),
    paragraph('article','제1조(목적)  공백과\n줄바꿈을 보존한다.'),
    paragraph('item','① 별도 항의 본문\t끝.'),
  ]));
  const before=JSON.stringify(source);
  const layout=buildLayout(source);
  assert.equal(JSON.stringify(source),before);
  assert.equal(layout.format,'doc2excel-layout/3');
  assert.deepEqual(layout.units.map(unit=>unit.unit_id),['title','article','item']);
  assert.deepEqual(layout.units.map(unit=>unit.body_text),source.blocks!.map(block=>block.text));
  for(const unit of layout.units){
    assert.equal(unit.content_sha256,createHash('sha256').update(unit.body_text).digest('hex'));
    assert.equal(unit.sourceParts.map(part=>part.text).join(''),unit.body_text);
    assert.equal(layout.cells.filter(cell=>cell[6]===unit.unit_id).length,1);
    assert.match(unit.source_cell,/^[A-Z]+\d+$/);
  }
  assert.equal(layout.metrics.coveredParagraphs,3);
  assert.equal(layout.metrics.sourceTextExact,true);
  assert.deepEqual(buildLayout(source),layout,'Repeated builds should be deterministic.');
});

test('keeps display numbering separate from paragraph and table canonical text',()=>{
  const first={...paragraph('paragraph','번호 없는 원문'),displayPrefix:'1. '};
  const source=document([first,{id:'table',type:'table',table:{rows:1,cols:1,widthPt:400,columnWidthsPt:[400],cells:[{
    row:0,col:0,paragraphs:[
      {...paragraph('cell-a','첫 본문'),displayPrefix:'가. '},
      {...paragraph('cell-b','둘째 본문'),displayPrefix:'나. '},
    ],
  }]}}]);
  const layout=buildLayout(source);
  const unit=layout.units.find(unit=>unit.unit_id==='paragraph')!;
  assert.equal(unit.body_text,'번호 없는 원문');
  assert.equal(unit.displayPrefix,'1. ');
  assert.deepEqual(unit.displayInsertions,[{offset:0,text:'1. '}]);
  const cell=layout.units.find(unit=>unit.table_id==='table')!;
  assert.equal(cell.body_text,'첫 본문\n둘째 본문');
  assert.equal(cell.displayPrefix,'');
  let displayed=cell.body_text;
  for(const insertion of [...cell.displayInsertions].sort((a,b)=>b.offset-a.offset)){
    displayed=displayed.slice(0,insertion.offset)+insertion.text+displayed.slice(insertion.offset);
  }
  assert.equal(displayed,'가. 첫 본문\n나. 둘째 본문');
  assert.deepEqual(cell.sourceParts.map(part=>part.id),['cell-a','cell-b']);
});

test('retains table spans, parent mapping, and table-cell alignment independently of PDF body policy',()=>{
  const source=document([{id:'table',type:'table',table:{
    rows:2,cols:2,widthPt:400,columnWidthsPt:[200,200],
    cells:[
      {row:0,col:0,colSpan:2,paragraphs:[paragraph('heading','1. 표 안의 중앙 제목',{align:'center'})]},
      {row:1,col:0,paragraphs:[paragraph('left','왼쪽 셀',{align:'left'})]},
      {row:1,col:1,paragraphs:[paragraph('right','오른쪽 셀',{align:'right'})]},
    ],
  }}],{format:'pdf'});
  const layout=buildLayout(source);
  const heading=layout.units.find(unit=>unit.sourceParts.some(part=>part.id==='heading'))!;
  const left=layout.units.find(unit=>unit.sourceParts.some(part=>part.id==='left'))!;
  const right=layout.units.find(unit=>unit.sourceParts.some(part=>part.id==='right'))!;
  assert.equal(layout.tables.length,1);
  assert.equal(heading.table_id,'table');
  assert.equal(heading.parent_table_id,'');
  assert(layout.merges.some(merge=>merge.range_ref===heading.source_range),'Spanning cell must have a merge.');
  const headCell=layout.cells.find(cell=>cell[6]===heading.unit_id)!;
  const leftCell=layout.cells.find(cell=>cell[6]===left.unit_id)!;
  const rightCell=layout.cells.find(cell=>cell[6]===right.unit_id)!;
  assert.equal(leftCell[0],rightCell[0]);
  assert(leftCell[0]>headCell[0]);
  assert(leftCell[1]<rightCell[1]);
  assert.equal(styleForUnit(layout,heading.unit_id).alignment.horizontal,'center');
  assert.equal(styleForUnit(layout,right.unit_id).alignment.horizontal,'right');
  assert.equal(layout.metrics.alignmentCorrections,0);
  assert.equal(layout.metrics.nonOverlapping,true);
});

test('normalizes PDF numbered body alignment while preserving titles, headings and geometry',()=>{
  const source=freezeDeep(document([
    paragraph('title','합성 시험 문서',{align:'center'}),
    paragraph('chapter','제1장 총칙',{align:'center'}),
    paragraph('section','제1절 적용',{align:'center'}),
    paragraph('article','제5조(분장) 다음 업무를 수행한다.',{align:'center'}),
    paragraph('item','5. 번호 항목의 본문',{align:'center'}),
    paragraph('circled','① 항의 본문',{align:'right'}),
    paragraph('letter','가. 목의 본문',{align:'center'}),
    paragraph('date','2026. 12. 5.',{align:'center'}),
  ],{format:'pdf'}));
  const before=buildLayout(source,{normalizePdfAlignment:false});
  const after=buildLayout(source);
  assert.deepEqual(after.alignmentNormalization.changes.map(change=>change.id),['article','item','circled','letter']);
  for(const id of ['article','item','circled','letter'])assert.equal(styleForUnit(after,id).alignment.horizontal,'left');
  for(const id of ['title','chapter','section','date'])assert.equal(styleForUnit(after,id).alignment.horizontal,'center');
  assert.deepEqual(after.units,before.units);
  assert.deepEqual(after.rows,before.rows);
  assert.deepEqual(after.columns,before.columns);
  assert.deepEqual(after.merges,before.merges);
  const normalized=normalizePdfAlignment(source);
  assert.equal(normalizePdfAlignment(normalized.source).changes.length,0,'Normalization should be idempotent.');
  assert.equal(buildLayout({...source,format:'hwpx'}).metrics.alignmentCorrections,0);
  assert.equal(buildLayout({source:{title:source.title,format:'pdf'},blocks:source.blocks}).metrics.alignmentCorrections,4,'Nested parser metadata should remain supported.');
});

test('keeps nested-table text and its relationship to the parent table',()=>{
  const inner:SourceBlock={id:'inner',type:'table',table:{rows:1,cols:1,widthPt:200,columnWidthsPt:[200],cells:[{row:0,col:0,paragraphs:[paragraph('inner-text','중첩 표의 본문')]}]}};
  const source=document([{id:'outer',type:'table',table:{rows:1,cols:1,widthPt:400,columnWidthsPt:[400],cells:[{row:0,col:0,paragraphs:[paragraph('outer-text','부모 셀의 본문')],nestedTables:[inner]}]}}]);
  const layout=buildLayout(source);
  assert.deepEqual(layout.units.map(unit=>unit.body_text),['부모 셀의 본문','중첩 표의 본문']);
  const child=layout.units.find(unit=>unit.table_id==='inner')!;
  assert.equal(child.parent_table_id,'outer');
  assert.equal(layout.metrics.nestedTables,1);
  assert(layout.warnings.some(warning=>warning.includes('Nested table')));
});

test('preserves very long paragraphs and bounds physical row height',()=>{
  const text='제1조 긴 본문\n'+('한글과 emoji 😀, 공백을 보존한다.\n'.repeat(2400));
  const source=freezeDeep(document([paragraph('long',text)]));
  const layout=buildLayout(source);
  assert(layout.units.length>1,'Long text should be split into Excel-safe fragments.');
  assert.equal(layout.units.map(unit=>unit.body_text).join(''),text);
  assert(layout.units.every(unit=>unit.body_text.length<=32767));
  assert.equal(new Set(layout.units.map(unit=>unit.unit_id)).size,layout.units.length);
  let next=0;
  for(const unit of layout.units){
    const part=unit.sourceParts[0];
    assert.equal(part.id,'long');
    assert.equal(part.start,next);
    assert.equal(text.slice(part.start,part.end),unit.body_text);
    next=part.end!;
    assert(!/[\uD800-\uDBFF]$/.test(unit.body_text),'Do not split a surrogate pair.');
  }
  assert.equal(next,text.length);
  assert(layout.rows.every(row=>row.height_pt<=409));
  assert.equal(layout.metrics.estimatedHeights,true);
});

test('rejects empty documents and out-of-range table dimensions instead of claiming success',()=>{
  assert.throws(()=>buildLayout(document([])),/No extractable text/);
  assert.throws(()=>buildLayout(document([paragraph('blank',' \n\t ')])),/No extractable text/);
  assert.throws(()=>buildLayout(document([{id:'oversized',type:'table',table:{rows:100001,cols:1,cells:[]}}])),/Table dimensions exceed/);
  let nested:SourceBlock={id:'leaf',type:'table',table:{rows:1,cols:1,cells:[{row:0,col:0,paragraphs:[paragraph('leaf-text','본문')]}]}};
  for(let i=0;i<34;i++)nested={id:'outer-'+i,type:'table',table:{rows:1,cols:1,cells:[{row:0,col:0,nestedTables:[nested]}]}};
  assert.throws(()=>buildLayout(document([nested])),/nesting exceeds/);
});

test('unfolds overlapping cells without dropping either source text',()=>{
  const source=document([{id:'bad-table',type:'table',table:{rows:1,cols:1,widthPt:400,columnWidthsPt:[400],cells:[
    {row:0,col:0,paragraphs:[paragraph('one','첫 번째 원문')]},
    {row:0,col:0,paragraphs:[paragraph('two','두 번째 원문')]},
  ]}}]);
  const layout=buildLayout(source);
  assert.deepEqual(layout.units.map(unit=>unit.body_text),['첫 번째 원문','두 번째 원문']);
  assert.equal(layout.flattenedTables.length,1);
  assert(layout.warnings.some(warning=>warning.includes('Overlapping source table cells')));
  assert.equal(layout.metrics.nonOverlapping,true);
  assert.equal(layout.metrics.sourceTextExact,true);
});
