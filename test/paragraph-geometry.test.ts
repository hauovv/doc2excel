import test from 'node:test';
import assert from 'node:assert/strict';
import { planParagraphGeometry } from '../src/paragraph-geometry.ts';
import type { SourceBlock } from '../src/types.ts';

function paragraph(id: string, text: string, index: number): SourceBlock {
  return { id, text, type: 'paragraph', sourceIndex: index, sectionIndex: 0,
    style: { align: 'justify', indentPt: -12, marginLeftPt: 0, fontSizePt: 13, fontName: 'Example' },
    lineSegments: [{ vertpos: index * 2340, vertsize: 1300, spacing: 1040 }] };
}
const options = { format: 'hwp', measureWidth: (text: string) => text.length * 4 };

test('only the display prefix changes; source objects, raw spaces and identifiers remain intact', () => {
  const blocks = [paragraph('numbered', '  8.1.5 처리 원칙에 따라', 10), paragraph('continued', '                   나머지 내용을 기록한다.', 11)];
  const before = structuredClone(blocks);
  for (const p of blocks) { Object.freeze(p.style); Object.freeze(p); }
  Object.freeze(blocks);
  const plan = planParagraphGeometry(blocks, options);
  assert.equal(plan.size, 1);
  assert.deepEqual(plan.get(blocks[1]!), { additionalLeftPt: options.measureWidth('  8.1.5 '), displayEdits: [{ offset: 0, deleteCount: 19, text: '' }], continuationOf: 'numbered' });
  assert.deepEqual(blocks, before);
});

test('successive continuations keep the same numbered parent and body start', () => {
  const blocks = [paragraph('a', '  2.3.1 처리 순서', 0), paragraph('b', '       첫 번째 설명', 1), paragraph('c', '           이어지는 설명', 2)];
  const plan = planParagraphGeometry(blocks, options);
  assert.equal(plan.size, 2);
  assert.equal(plan.get(blocks[1]!)!.continuationOf, 'a');
  assert.equal(plan.get(blocks[2]!)!.continuationOf, 'a');
  assert.equal(plan.get(blocks[1]!)!.additionalLeftPt, plan.get(blocks[2]!)!.additionalLeftPt);
});

test('notes, bullets, titles, tables, missing metadata and discontinuous paragraphs remain unchanged', () => {
  const anchor = paragraph('a', '  2.3.1 처리 순서', 0);
  const variants: SourceBlock[] = [
    paragraph('b', '       [참고] 별도 주석', 1),
    paragraph('b', '       - 별도 목록', 1),
    paragraph('b', '       가. 별도 항목', 1),
    paragraph('b', '       제2조 별도 조항', 1),
    { ...paragraph('b', '       새로운 제목', 1), style: { ...anchor.style, bold: true } },
    { ...paragraph('b', '       같은 문장', 1), type: 'table', table: { cells: [] } },
    { ...paragraph('b', '       같은 문장', 1), lineSegments: undefined },
    { ...paragraph('b', '       같은 문장', 1), pageBreak: true },
    { ...paragraph('b', '       같은 문장', 1), sourcePage: 2 },
    { ...paragraph('b', '       같은 문장', 1), sectionIndex: 1 },
    { ...paragraph('b', '       같은 문장', 1), sourceIndex: 3 },
    { ...paragraph('b', '       같은 문장', 1), lineSegments: [{ vertpos: 6000, vertsize: 1300, spacing: 1040 }] },
    { ...paragraph('b', '       같은 문장', 1), style: { ...anchor.style, indentPt: 0 } },
    paragraph('b', '   작은 들여쓰기는 보존', 1),
  ];
  for (const candidate of variants) assert.equal(planParagraphGeometry([anchor, candidate], options).size, 0, candidate.text);
  const body = paragraph('b', '       같은 문장', 1);
  assert.equal(planParagraphGeometry([anchor, body], { ...options, format: 'pdf' }).size, 0);
  assert.equal(planParagraphGeometry([anchor, body], { ...options, enabled: false }).size, 0);
  assert.equal(planParagraphGeometry([anchor, { text: '' }, body], options).size, 0);
});

test('invalid measurement fails instead of producing invalid worksheet coordinates', () => {
  const blocks = [paragraph('a', '  2.3.1 처리 순서', 0), paragraph('b', '       설명을 이어 쓴다.', 1)];
  assert.throws(() => planParagraphGeometry(blocks, { ...options, measureWidth: () => NaN }), /finite/);
});

test('duplicate source identifiers are never used as continuation links', () => {
  const blocks = [paragraph('same', '  2.3.1 첫 문단', 0), paragraph('body', '       다음 문단', 1), paragraph('same', '  2.3.2 다른 문단', 2)];
  assert.equal(planParagraphGeometry(blocks, options).size, 0);
  const repeatedBody = [paragraph('anchor', '  2.3.1 첫 문단', 0), paragraph('body', '       다음 문단', 1), paragraph('body', '       마지막 문단', 2)];
  assert.equal(planParagraphGeometry(repeatedBody, options).size, 0);
});
