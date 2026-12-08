import test from 'node:test';
import assert from 'node:assert/strict';
import {buildLayout} from '../src/layout.ts';
import type {SourceBlock,SourceParagraph} from '../src/types.ts';
const p=(id:string,text:string,style:SourceParagraph['style']={}):SourceBlock=>({id,type:'paragraph',text,style,sectionIndex:0});
const t=(id:string):SourceBlock=>({id,type:'table',sectionIndex:0,table:{rows:2,cols:2,columnWidthsPt:[100,100],cells:[
 {row:0,col:0,colSpan:2,paragraphs:[p(id+'/a','구분 / 기준')]},
 {row:1,col:0,paragraphs:[p(id+'/b','시험값')]},{row:1,col:1,paragraphs:[p(id+'/c','100')]}
]}});
const build=(blocks:SourceBlock[])=>buildLayout({title:'합성 문서',format:'hwp',blocks});

test('one selection covers the whole table and its immediately preceding caption',()=>{
 const blocks=[p('article','제1조(기준) 다음 표의 기준을 따른다.'),p('caption','[별표 1]'),p('subtitle','지급 기준',{align:'center'}),t('table'),p('after','제2조(기타) 다른 본문이다.')];
 const before=structuredClone(blocks),layout=build(blocks),group=layout.selection_groups![0];
 assert.deepEqual(blocks,before);
 assert.equal(layout.selection_groups!.length,1);
 assert.equal(group.anchor_unit_id,'caption');
 assert.deepEqual(group.title_unit_ids,['caption','subtitle']);
 assert.equal(group.unit_ids.length,5);
 assert(!group.unit_ids.includes('article'));assert(!group.unit_ids.includes('after'));
 for(const unit of layout.units.filter(u=>u.table_id))assert(group.unit_ids.includes(unit.unit_id));
});

test('a table without a caption anchors its first nonempty cell, not each row',()=>{
 const layout=build([p('intro','이 조항에 해당하는 내용은 아래와 같다.'),t('table')]);
 const group=layout.selection_groups![0];
 assert.equal(group.anchor_unit_id,'table/r0/c0');assert.deepEqual(group.title_unit_ids,[]);assert.equal(group.unit_ids.length,3);
});

test('nested tables and unfolded cells retain a single outer-table choice',()=>{
 const outer=t('outer');outer.table!.cells![1].nestedTables=[t('inner')];
 const layout=build([outer]),group=layout.selection_groups![0];
 assert.equal(layout.selection_groups!.length,1);
 assert.deepEqual(group.table_ids,['inner','outer']);
 assert.equal(group.unit_ids.length,6);
 const bad=t('bad');bad.table!.cells!.push({row:1,col:0,paragraphs:[p('overlap','겹친 셀도 보존')]});
 outer.table!.cells![1].nestedTables=[bad];
 const flattened=build([outer]);
 assert.equal(flattened.selection_groups!.length,1);
 assert.equal(flattened.selection_groups![0].unit_ids.length,7);
});

test('a separate large title table joins the following data table and caption label',()=>{
 const title:SourceBlock={id:'title-table',type:'table',sectionIndex:0,table:{rows:1,cols:1,cells:[{row:0,col:0,paragraphs:[p('title-text','공무직 지급 기준',{fontSizePt:22,bold:true,align:'center'})]}]}};
 const layout=build([p('label','[별표 2]'),title,t('data')]);
 assert.equal(layout.selection_groups!.length,1);
 const group=layout.selection_groups![0];
 assert.equal(group.anchor_unit_id,'label');
 assert.deepEqual(group.title_unit_ids,['label','title-table/r0/c0']);
 assert.deepEqual(group.table_ids,['data','title-table']);
});

test('nearby unrelated articles, dates and captions of the next table are not absorbed',()=>{
 const layout=build([p('date','(2026. 1. 1. 시행)'),t('a'),p('caption','[별표 3] 신청 기준'),t('b')]);
 assert.equal(layout.selection_groups!.length,2);
 const [a,b]=layout.selection_groups!;
 assert(!a.unit_ids.includes('date'));assert(!a.unit_ids.includes('caption'));
 assert.equal(b.anchor_unit_id,'caption');
});

test('numbered noun captions and intervening table metadata remain part of the table',()=>{
 const layout=build([p('caption','3.2.1 본 사'),p('note','○ 근거 : 합성 규정'),t('a')]);
 const group=layout.selection_groups![0];
 assert.equal(group.anchor_unit_id,'caption');assert(group.unit_ids.includes('note'));assert.deepEqual(group.title_unit_ids,['caption']);
});

test('bracketed appendix and square-bullet captions are distinct from circled paragraph numbers',()=>{
 const layout=build([p('label','【별표 1】 시험 기준 <개정 2026.1.1.>'),p('title','시험 기준표',{align:'center'}),p('sub','□ 공통사항표'),t('a')]);
 assert.deepEqual(layout.selection_groups![0].title_unit_ids,['label','title','sub']);
 assert.equal(layout.selection_groups![0].anchor_unit_id,'label');
 const independent=build([p('numbered','① 제목처럼 보이는 본문',{align:'center',bold:true}),t('b')]);
 assert(!independent.selection_groups![0].unit_ids.includes('numbered'));
});
