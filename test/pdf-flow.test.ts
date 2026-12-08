import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { planPdfFlow } from '../src/pdf-flow.ts';
import type { SourceBlock } from '../src/types.ts';

function paragraph(id: string, text: string, index = 0, page = 2, bounds = [68, 100, 539, 150]): SourceBlock {
  return { id, text, type: 'paragraph', sourceMethod: 'pdf-text-layer', sourcePage: page, sectionIndex: page - 1, sourceIndex: index,
    sourceBboxPt: bounds, content_sha256: createHash('sha256').update(text).digest('hex'),
    style: { fontName: 'Default', fontSizePt: 12, bold: false, align: 'left' } };
}
const options = { format: 'pdf', sections: Array.from({ length: 3 }, () => ({ page: { widthPt: 595, heightPt: 842 } })) };
function shown(p: SourceBlock, all: SourceBlock[] = [p]): string {
  let text = p.text!;
  for (const e of [...(planPdfFlow(all, options).paragraphs.get(p)?.displayEdits ?? [])].reverse()) text = text.slice(0, e.offset) + e.text + text.slice(e.offset + e.deleteCount);
  return text;
}

test('a synthetic definition rejoins its physical wrap while preserving its amendment line and immutable source', () => {
  const p = paragraph('definition', '5. "검토"란 예제 자료의 내용이 담당 부서의 업무 범위에 해당하거나 다른 담당자의 확인이 필요한\n것일 때 해당 담당자에게 자료를 전달하고 의견을 받는 것을 말한다.\n[본조신설 2030.5.1.]');
  const before = structuredClone(p);
  Object.freeze(p.style); Object.freeze(p.sourceBboxPt); Object.freeze(p);
  const plan = planPdfFlow(Object.freeze([p]), options);
  assert.deepEqual(plan.paragraphs.get(p)?.displayEdits, [{ offset: p.text!.indexOf('\n'), deleteCount: 1, text: ' ' }]);
  assert.equal(shown(p).includes('필요한 것일 때'), true);
  assert.equal(shown(p).includes('말한다.\n[본조신설'), true);
  assert.deepEqual(p, before);
});

test('corroborated word splits and narrow grammar do not insert spaces inside words', () => {
  const examples = [
    ['1. 결재권자는 하위자가 제출한 문서\n를 검토하여 처리한다.', '문서를', '다른 문서를 보관한다.'],
    ['2. 결재권을 정해진 절차에 따라 위임받은 직원\n이 행하는 결재이다.', '직원이', '해당 직원이 확인한다.'],
    ['3. 그 밖의 부득이한 사유로 결재를 할 수 없\n을 때 대신 처리한다.', '없을', ''],
    ['②예제 표의 담당자가 검토한 것으로 처리한다.(개\n정 2030.5.1.)', '(개정', ''],
    ['제3조에서 정하는 내용은 별표의 “사항\n표”라 하는 문서이다.', '사항표', '사항표에 따른다. 사항표를 확인한다. 사항표'],
  ];
  for (const [text, expected, evidence] of examples) {
    const p = paragraph('a', text!);
    const data = evidence ? [p, paragraph('evidence', evidence, 1)] : [p];
    assert.ok(shown(p, data).includes(expected!), shown(p, data));
  }
});

test('unresolved compounds and conflicting document spelling retain the source break', () => {
  const unknown = paragraph('a', '제5조의 중요사항은 조직관리와 경영, 영업수\n지와 자산운용에 관한 사항이다.');
  assert.equal(shown(unknown), unknown.text);
  const conflict = paragraph('b', '이 문서가 정하는 업무는 다음과 같은 거래\n내역을 기록하는 것이다.');
  assert.equal(shown(conflict, [conflict, paragraph('c', '거래내역을 확인하며 거래 내역을 보관한다.')]), conflict.text);
});

test('paragraph markers, revision history, blank lines and extracted table columns remain structural', () => {
  const samples = [
    '이 절차에 따라 담당자가 확인해야 하는 사항을 기록한다.\n① 다음 항의 내용',
    '이 절차에 따라 담당자가 확인해야 하는 사항을 기록한다\n가. 다음 목의 내용',
    '이 절차에 따라 담당자가 확인해야 하는 사항을 기록한다\n(1) 다음 세부항목',
    '이 절차에 따라 담당자가 확인해야 하는 사항을 기록한다\n\n관련된 추가 설명',
    '제 정 2030.05.01.\n개 정( 1) 2031.06.02.',
    '3 예제 문서의 작성, 변경 및 검토\n가.작성및변경(예제자료에한함)　　◯ 담당자사전검토',
    '다. 자료 안내 및 의견회신\n(1) 주요사항\n(가)예제 문서 변경에 관한 사항　　◯\n(나) 기타 사항 ◯',
  ];
  for (const text of samples) { const p = paragraph('a', text); assert.equal(shown(p), text); }
  const cell = paragraph('cell', '이 문서를 처리하는 데 필요한\n것일 때 확인한다.');
  const table: SourceBlock = { type: 'table', table: { cells: [{ row: 0, col: 0, paragraphs: [cell] }] } };
  assert.equal(planPdfFlow([table], options).paragraphs.size, 0);
});

test('a synthetic page split proposes 본다 and classifies the intervening footer without changing any unit', () => {
  const anchor = paragraph('page-two-anchor', '⑥예제 표를 다른 부서에 적용하는 경우에는 해당 부서장을 검토 책임자로 본', 23, 2, [70, 755, 539, 768]);
  const footer = paragraph('page-two-footer', '- 2 -', 24, 2, [287, 799, 308, 809]);
  const continuation = paragraph('page-three-continuation', '다.(신설 2030.5.1.)', 25, 3, [70, 54, 164, 66]);
  const evidence = paragraph('page-three-evidence', '⑦다른 예제 자료도 동일한 것으로 본다.(신설 2031.6.2.)', 26, 3);
  const blocks = [anchor, footer, continuation, evidence], before = structuredClone(blocks);
  const plan = planPdfFlow(blocks, options);
  assert.deepEqual(plan.continuationGroups, [{ anchor, continuation, separator: '', skippedFooters: [footer] }]);
  assert.deepEqual([...plan.footers], [footer]);
  assert.equal(anchor.text! + plan.continuationGroups[0]!.separator + continuation.text, anchor.text! + '다.(신설 2030.5.1.)');
  assert.deepEqual(blocks, before);
  assert.equal(planPdfFlow(blocks, { format: 'pdf' }).continuationGroups.length, 0);
  assert.equal(planPdfFlow(blocks, { format: 'pdf' }).footers.size, 0);
});

test('cross-page inference rejects new list items, intervening content, duplicate IDs and missing geometry', () => {
  const anchor = paragraph('anchor', '⑥이 규정의 담당 부서를 다음과 같이 정한 것으로 본', 1, 2, [70, 755, 539, 768]);
  const next = paragraph('next', '다.(신설 2030.5.1.)', 2, 3, [70, 54, 164, 66]);
  const evidence = paragraph('evidence', '본다.', 3, 3);
  const variants = [
    { ...next, text: '다. 별개의 목록 항목이다.' },
    { ...next, sourceBboxPt: undefined },
    { ...next, sourceBboxPt: [70, 400, 164, 412] },
    { ...next, sourcePage: 4 },
    { ...next, sourceIndex: 4 },
    { ...next, pageBreak: true },
  ];
  for (const candidate of variants) assert.equal(planPdfFlow([anchor, candidate, evidence], options).continuationGroups.length, 0);
  assert.equal(planPdfFlow([anchor, paragraph('extra', '다른 내용', 2, 2), { ...next, sourceIndex: 3 }, evidence], options).continuationGroups.length, 0);
  assert.equal(planPdfFlow([anchor, next, evidence, { type: 'table', cells: [{ row: 0, col: 0, paragraphs: [{ ...anchor }] }] }], options).continuationGroups.length, 0);
  assert.equal(planPdfFlow([anchor, next, evidence], { ...options, enabled: false }).continuationGroups.length, 0);
});

test('UTF-16 offsets and CRLF deletion lengths preserve supplementary characters', () => {
  const p = paragraph('unicode', '업무 🔎 이 문서의 내용을 확인하고 협조가 필요한\r\n것일 때 담당 부서에서 확인한다.');
  const plan = planPdfFlow([p], options);
  assert.deepEqual(plan.paragraphs.get(p)?.displayEdits, [{ offset: p.text!.indexOf('\r\n'), deleteCount: 2, text: ' ' }]);
  assert.ok(shown(p).includes('🔎'));
  assert.ok(shown(p).includes('필요한 것일'));
});

test('a wrapped inline revision date flows while a separate amendment note stays on its own line', () => {
  const p = paragraph('wrapped-revision', '⑤제1항에도 불구하고 예제 표 “1. 자료 작성 ~ 3. 자료 보관”에 관한\n사항을 별도 부서에 적용할 경우에는 검토 담당자를 승인 담당자로 본다.(신설\n2030.5.1.)');
  assert.equal(shown(p), p.text!.replace('관한\n사항을', '관한 사항을').replace('(신설\n2030', '(신설 2030'));
  const date = paragraph('date', '이 절차는 원칙에 따라 정하는 사항이다.(개정 2030.\n5.1.)');
  assert.ok(shown(date).includes('(개정 2030.5.1.)'));
  const label = paragraph('label', '②예제 표의 승인 담당자가 확인할 내용을 다른 담당 부서에 적용하는 경우에는 담당자가 다시 확인한다.(개\n정 2030.5.1., 2031.6.2.)');
  assert.ok(shown(label, [label, paragraph('history', '개 정 2030.05.01.')]).includes('(개정 2030'));
});

test('same-page physical lines join a numbered body item, including a misinferred centered continuation', () => {
  const a = paragraph('a', '제1조(목적) 이 규정은 처리하는 자료의 보관 기준과 업무에 사용하는 개인', 0, 1, [33, 222, 542, 232]);
  const b = paragraph('b', '정보 관리 및 개인정보 처리 기준과 관련 자료의 유출 예방 조치', 1, 1, [43, 240, 545, 250]);
  b.style!.align = 'center';
  const c = paragraph('c', '등에 관한 사항을 정한다.', 2, 1, [43, 258, 420, 268]);
  const data = [a,b,c], before = structuredClone(data);
  const settings = { format:'pdf', sections:[{page:{widthPt:594,heightPt:840,marginsPt:{left:42.51,right:42.51}}}] };
  const plan=planPdfFlow(data,settings);
  assert.deepEqual(plan.continuationGroups.map(x=>[x.anchor.id,x.continuation.id,x.separator]),[['a','b',''],['b','c',' ']]);
  assert.deepEqual(data,before);
  for(const candidate of [
    {...b,text:'1의2. 별도의 번호 항목'},
    {...b,text:'① 새 항의 내용'},
    {...b,text:'[개정 2030.1.1.]'},
    {...b,sourceBboxPt:[43,270,545,280]},
    {...b,sourceIndex:3},
    {...b,pageBreak:true},
    {...b,style:{...b.style,bold:true}},
  ]) assert.equal(planPdfFlow([a,candidate],settings).continuationGroups.length,0);
  assert.equal(planPdfFlow([{...a,sourceBboxPt:[33,222,300,232]},b],settings).continuationGroups.length,0);
  assert.equal(planPdfFlow([{...a,text:a.text+'.'},b],settings).continuationGroups.length,0);
  assert.equal(planPdfFlow([a,{type:'table',cells:[]},b],settings).continuationGroups.length,0);
  assert.equal(planPdfFlow(data,{format:'hwp',sections:settings.sections}).continuationGroups.length,0);
  assert.equal(planPdfFlow(data,{format:'pdf'}).continuationGroups.length,0);
});

test('hanging first lines and observed inflections reflow without changing separate numbered items',()=>{
 const settings={format:'pdf',sections:[{page:{widthPt:594,heightPt:840,marginsPt:{left:42,right:42}}}]};
 const cases=[
  ['다. 이 기준을 적용하여 관리하는 모든 추가 정보의 사','용·결합에 관한 사항을 정한다.','사용하는',''],
  ['2. 이 기준을 적용하여 관리하는 모든 식별 정보의 여','권번호를 확인한다.','여권번호',''],
  ['2. 이 기준을 적용하여 관리하는 모든 외국인등록','번호를 확인한다.','외국인등록번호',''],
  ['4. 이 기준을 적용하여 관리하는 모든 식별 정보를 암','호화한 정보를 말한다.','암호화',''],
  ['1의2. 이 기준을 적용하여 관리하는 모든 추가 정보가','없이는 특정인을 알아볼 수 없다.','',' '],
  ['3. 이 기준을 적용하여 관리하는 모든 신체적·','생리적 특징을 말한다.','',''],
  ['3. 이 기준을 적용하여 관리하는 관련 법률에 따른','범죄경력자료에 해당하는 정보를 말한다.','',' '],
 ];
 for(const [left,right,evidence,separator] of cases){
  const a=paragraph('a',left,0,1,[33,222,542,232]),b=paragraph('b',right,1,1,[70,240,545,250]);
  const blocks=[a,b,paragraph('evidence',evidence,2,1,[43,300,200,310])];
  assert.deepEqual(planPdfFlow(blocks,settings).continuationGroups.map(g=>g.separator),[separator],left+' / '+right);
  const outdent={...a,sourceBboxPt:[90,222,580,232]};
  assert.equal(planPdfFlow([outdent,b,...blocks.slice(2)],settings).continuationGroups.length,0);
 }
});

test('a removed suffix cannot count the left fragment itself as evidence for joining two words',()=>{
 for(const [left,right,expected] of [
  ['이 문서의 업무를 정해진 절차에 따라 수행하는 담당자가','이 기준을 확인한다.','담당자가 이 기준'],
  ['이 문서에 관하여 정해진 별도의 관련 규정이 없는','한 담당자가 확인한다.','없는 한 담당자가'],
  ['이 문서에서 업무 담당자가 교육기관 등에서','한 강의를 확인한다.','등에서 한 강의'],
 ]){
  const value=paragraph('x',left+'\n'+right);
  assert.equal(shown(value),left+' '+right);
  assert.ok(shown(value).includes(expected));
 }
});

test('an article heading stays on its line while a wrapped body before a demonstrative or purpose rejoins',()=>{
 const title='제3조(평가의 실시 및 보고)';
 const body='업무 담당자는 정해진 평가 절차를 주관하여 실시하고 별도 규정의 직원 목록 등';
 const next='그 결과를 담당 부서에 보고하여야 한다.';
 const item=paragraph('article',title+'\n'+body+'\n'+next);
 assert.equal(shown(item),title+'\n'+body+' '+next);
 assert.equal((shown(item).match(/\n/g)||[]).length,1);
 const purpose=paragraph('purpose','제1조(목적)\n이 규정은 업무 담당자의 문서 관리 및 평가에 관한 사항을 규정함을\n목적으로 한다.');
 assert.equal(shown(purpose),'제1조(목적)\n이 규정은 업무 담당자의 문서 관리 및 평가에 관한 사항을 규정함을 목적으로 한다.');
 const original=paragraph('history','개 정 2030.1.1.\n개 정 2031.2.1.');
 assert.equal(shown(original),original.text);
 const separate=paragraph('separate',title+'\n'+body+'\n① 다음 항은 별도 항목이다.');
 assert.equal(shown(separate),separate.text);
});
