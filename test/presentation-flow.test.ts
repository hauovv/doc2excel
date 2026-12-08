import test from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {buildLayout} from '../src/layout.ts';
import {resolvePresentationTexts} from '../src/presentation-flow.ts';
import type {DocumentSource, LayoutResult, SourceBlock} from '../src/types.ts';

// Entirely synthetic: no institution documents or extracted source paragraphs.
function paragraph(id:string, text:string, page:number, index:number, box:number[]):SourceBlock {
  return {id, text, type:'paragraph', sourceMethod:'pdf-text-layer', sourcePage:page,
    sectionIndex:page-1, sourceIndex:index, sourceBboxPt:box,
    style:{fontName:'Example', fontSizePt:12, align:'left'}};
}
function source():DocumentSource {
  return {title:'합성 시험 문서', format:'pdf',
    sections:[{page:{widthPt:600,heightPt:800}},{page:{widthPt:600,heightPt:800}}],
    blocks:[
      paragraph('leader','⑥ 이 문단은 여러 페이지에 걸친 연결을 확인하는 합성 자료로, 검토를 한',1,0,[40,700,560,760]),
      paragraph('footer','- 1 -',1,1,[280,770,320,790]),
      paragraph('member','다.(신설 2030.1.1.)',2,2,[40,30,560,90]),
      paragraph('separate','제2조(시험) 별도 작업을 한다.',2,3,[40,120,560,160]),
    ]};
}
function fixture():LayoutResult {
  const layout=buildLayout(source());
  assert.deepEqual(layout.presentation_flow?.groups,[{leader_unit_id:'leader',members:[{unit_id:'member',separator:''}]}]);
  return layout;
}

test('same-page reflow has one left-aligned selectable leader and preserves every source unit',()=>{
 const input:DocumentSource={title:'합성 시험',format:'pdf',sections:[{page:{widthPt:594,heightPt:840,marginsPt:{left:42.51,right:42.51}}}],blocks:[
  paragraph('a','제1조(목적) 이 규정은 처리하는 자료의 보관 기준과 업무에 사용하는 개인',1,0,[33,222,542,232]),
  {...paragraph('b','정보 관리 및 개인정보 처리 기준과 관련 자료의 유출 예방 조치',1,1,[43,240,545,250]),style:{fontName:'Example',fontSizePt:12,align:'center'}},
  paragraph('c','등에 관한 사항을 정한다.',1,2,[43,258,420,268]),
  paragraph('next','제2조(별도) 다른 항목을 표시한다.',1,3,[33,290,542,300]),
 ]};
 const before=structuredClone(input),layout=buildLayout(input),display=resolvePresentationTexts(layout);
 assert.deepEqual(input,before);
 assert.equal(layout.units.length,4);
 assert.match(display.get('a')!,/개인정보/);
 assert.match(display.get('a')!,/조치 등에/);
 const anchor=layout.cells.find(c=>c[6]==='a')!;
 assert.equal(JSON.parse(layout.styles.find(s=>s.style_id===anchor[5])!.properties_json).alignment.horizontal,'left');
 const hidden=new Set(layout.presentation_flow!.hidden_units.map(u=>u.unit_id));
 assert.equal(layout.units.filter(u=>['a','b','c'].includes(u.unit_id)&&!hidden.has(u.unit_id)).length,1);
 for(const p of input.blocks!)assert.equal(layout.units.find(u=>u.unit_id===p.id)!.body_text,p.text);
});
function rangeRows(layout:LayoutResult,id:string):number[] {
  const range=layout.units.find(unit=>unit.unit_id===id)!.source_range;
  const [start,end]=range.split(':').map(value=>Number(value.replace(/[A-Z]/g,'')));
  return Array.from({length:end-start+1},(_,i)=>start+i);
}
function setHidden(layout:LayoutResult,id:string,hidden:boolean):void {
  for(const number of rangeRows(layout,id)) {
    const row=layout.rows.find(value=>value.row_no===number)!;
    const attributes=JSON.parse(row.attributes_json);
    if(hidden)attributes.hidden='1'; else delete attributes.hidden;
    row.attributes_json=JSON.stringify(attributes);
  }
}

test('cross-page display joins retain canonical text, IDs, hashes and one anchor per original unit',()=>{
  const input=source(),before=structuredClone(input),layout=buildLayout(input);
  const beforeUnits=structuredClone(layout.units);
  const display=resolvePresentationTexts(layout);
  assert.deepEqual(input,before);
  assert.deepEqual(layout.units,beforeUnits);
  assert.equal(layout.units.length,input.blocks!.length);
  for(const block of input.blocks!) {
    const unit=layout.units.find(value=>value.unit_id===block.id)!;
    assert.equal(unit.body_text,block.text);
    assert.equal(unit.content_sha256,createHash('sha256').update(block.text!).digest('hex'));
    assert.equal(layout.cells.filter(cell=>cell[2]==='text'&&cell[6]===block.id).length,1);
  }
  assert.equal(display.get('leader'),input.blocks![0].text!+input.blocks![2].text!);
  assert.equal(display.get('member'),input.blocks![2].text);
  assert.equal(display.get('footer'),'- 1 -');
  assert.equal(display.get('separate'),input.blocks![3].text);
  assert.deepEqual(layout.presentation_flow?.hidden_units.map(item=>[item.unit_id,item.reason]).sort(),
    [['footer','page-footer'],['member','joined-continuation']]);
  for(const id of ['footer','member'])for(const number of rangeRows(layout,id))
    assert.equal(JSON.parse(layout.rows.find(row=>row.row_no===number)!.attributes_json).hidden,'1');
  for(const number of rangeRows(layout,'leader'))
    assert.notEqual(JSON.parse(layout.rows.find(row=>row.row_no===number)!.attributes_json).hidden,'1');
});

test('display edits and explicit separators apply without rewriting member source text',()=>{
  const layout=fixture(),member=layout.units.find(unit=>unit.unit_id==='member')!;
  member.displayInsertions=[{offset:0,text:'[표시]'}];
  layout.presentation_flow!.groups[0].members[0].separator=' ';
  const before=structuredClone(layout);
  const display=resolvePresentationTexts(layout);
  assert.equal(display.get('member'),'[표시]'+member.body_text);
  assert.equal(display.get('leader'),layout.units.find(unit=>unit.unit_id==='leader')!.body_text+' [표시]'+member.body_text);
  assert.deepEqual(layout,before);
});

test('documents without presentation flow keep independent unit displays',()=>{
  const layout=fixture(); delete layout.presentation_flow;
  const display=resolvePresentationTexts(layout);
  for(const unit of layout.units)assert.equal(display.get(unit.unit_id),unit.body_text);
});

test('missing references, duplicate members/leaders and orphaned continuations are rejected',()=>{
  const mutations:Array<[string,(layout:LayoutResult)=>void,RegExp]>=[
    ['missing member',layout=>{layout.presentation_flow!.groups[0].members[0].unit_id='missing';},/flow member/i],
    ['missing leader',layout=>{layout.presentation_flow!.groups[0].leader_unit_id='missing';},/flow leader/i],
    ['duplicate member',layout=>{layout.presentation_flow!.groups[0].members.push({...layout.presentation_flow!.groups[0].members[0]});},/flow member/i],
    ['duplicate leader',layout=>{layout.presentation_flow!.groups.push(structuredClone(layout.presentation_flow!.groups[0]));},/flow leader/i],
    ['orphan member',layout=>{layout.presentation_flow!.groups=[];},/orphaned/i],
    ['missing hidden reference',layout=>{layout.presentation_flow!.hidden_units.push({unit_id:'missing',reason:'page-footer'});},/hidden unit/i],
  ];
  for(const [name,mutate,expected]of mutations){const layout=fixture();mutate(layout);assert.throws(()=>resolvePresentationTexts(layout),expected,name);}
});

test('hidden footer/member rows and visible leader rows are enforced',()=>{
  for(const id of ['footer','member']){
    const layout=fixture();setHidden(layout,id,false);
    assert.throws(()=>resolvePresentationTexts(layout),/visible row/i,id);
  }
  const visible=fixture();setHidden(visible,'leader',true);
  assert.throws(()=>resolvePresentationTexts(visible),/visible text shares a hidden row/i);
  const wrongFooter=fixture();wrongFooter.presentation_flow!.hidden_units.push({unit_id:'separate',reason:'page-footer'});setHidden(wrongFooter,'separate',true);
  assert.throws(()=>resolvePresentationTexts(wrongFooter),/invalid page footer/i);
});

test('cyclic membership, reverse canonical order and non-text separators are rejected',()=>{
  const cycle=fixture();cycle.presentation_flow!.groups.push({leader_unit_id:'member',members:[{unit_id:'leader',separator:''}]});
  assert.throws(()=>resolvePresentationTexts(cycle),/flow leader/i);
  const reverse=fixture();reverse.units.find(unit=>unit.unit_id==='member')!.ordinal=0;
  assert.throws(()=>resolvePresentationTexts(reverse),/flow member/i);
  const separator=fixture();separator.presentation_flow!.groups[0].members[0].separator='\n' as '';
  assert.throws(()=>resolvePresentationTexts(separator),/flow member/i);
});

test('composition exceeding one Excel cell is rejected without changing canonical units',()=>{
  const layout=fixture();layout.units.find(unit=>unit.unit_id==='leader')!.body_text='가'.repeat(32760);
  const before=structuredClone(layout.units);
  assert.throws(()=>resolvePresentationTexts(layout),/Excel cell limit/i);
  assert.deepEqual(layout.units,before);
});
