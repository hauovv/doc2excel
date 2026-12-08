import test from 'node:test';
import assert from 'node:assert/strict';
import {normalizePdfAlignment} from '../src/pdf-alignment.ts';
import type {DocumentSource,SourceBlock} from '../src/types.ts';
const p=(id:string,text:string,width=500):SourceBlock=>({id,type:'paragraph',text,sectionIndex:0,sourceMethod:'pdf-text-layer',sourceBboxPt:[42,200,42+width,210],style:{align:'center',bold:false,fontSizePt:10}});
test('wide unnumbered PDF body uses left alignment while captions and table cells retain their layout',()=>{
 const line=p('body','보호 기준과 관련하여 담당자가 처리하는 세부적인 사항을 정한다.');
 const source:DocumentSource={title:'시험 규정',format:'pdf',sections:[{page:{widthPt:594,heightPt:840,marginsPt:{left:42,right:42}}}],blocks:[
  p('cover','시험 규정',100),p('intro','제1조(목적) 이 규정의 적용 범위'),line,
  p('number','1의2. 이 규정의 별도 번호 항목'),
  p('heading','제2장 처리 기준',100),p('unscoped',line.text!),
  {type:'table',cells:[{row:0,col:0,paragraphs:[p('cell',line.text!)]}]},
 ]};
 const before=structuredClone(source),result=normalizePdfAlignment(source);
 assert.deepEqual(source,before);
 assert.equal(result.source.blocks![2].style!.align,'left');
 assert.equal(result.source.blocks![3].style!.align,'left');
 for(const i of [0,4,5])assert.equal(result.source.blocks![i].style!.align,'center');
 assert.deepEqual(result.source.blocks![6],source.blocks![6]);
 assert.equal(result.changes.find(c=>c.id==='body')!.reason,'full-width-pdf-body');
});

test('numbered form fields do not turn following declarations and signatures into prose',()=>{
 const source:DocumentSource={format:'pdf',sections:[{page:{widthPt:594,heightPt:840,marginsPt:{left:42,right:42}}}],blocks:[
  p('field','① 관련 직무',120),p('checks','[  ] 신청자 [  ] 관계자'),
  p('declaration','이 서류의 기재 사항에 따라 위와 같이 정해진 절차에 의한 처리를 신청합니다.'),
  p('date','년          월          일'),p('signature','담당부서장 귀중 신청인 (서명 또는 인)'),
 ]};
 const result=normalizePdfAlignment(source);
 for(const i of [2,3,4])assert.equal(result.source.blocks![i].style!.align,'center');
});
