import test from 'node:test';
import assert from 'node:assert/strict';
import { planPdfTableRegions } from '../src/pdf-table-selection.ts';
import type { SourceBlock } from '../src/types.ts';

const options = { format: 'pdf', sections: Array.from({ length: 4 }, () => ({ page: { widthPt: 600, heightPt: 840 } })) };
function paragraph(id: string, text: string, page: number, y: number, extra: Partial<SourceBlock> = {}): SourceBlock {
  return { id, type: 'paragraph', text, sourcePage: page, sectionIndex: page - 1, sourceMethod: 'pdf-text-layer',
    sourceBboxPt: [70, y, 520, y + 12], style: { fontSizePt: 11, align: 'left' }, ...extra };
}
function table(id: string, page: number, top = 55, bottom = 103, extraRows = false): SourceBlock {
  return { id, type: 'table', sourcePage: page, sectionIndex: page - 1, sourceBboxPt: [58, top, 550, bottom], table: {
    rows: extraRows ? 4 : 3, cols: 3, columnWidthsPt: [36, 340, 116], cells: [
      { row: 0, col: 0, colSpan: 3, paragraphs: [paragraph(id + '/heading', '공통사항', page, top)] },
      { row: 1, col: 0, rowSpan: 2, paragraphs: [paragraph(id + '/number', '일련\n번호', page, top + 16)] },
      { row: 1, col: 1, rowSpan: 2, paragraphs: [paragraph(id + '/body', '업 무 내 용', page, top + 16)] },
      { row: 1, col: 2, rowSpan: 2, paragraphs: [paragraph(id + '/note', '비 고', page, top + 16)] },
      ...(extraRows ? [{ row: 3, col: 0, colSpan: 3, paragraphs: [paragraph(id + '/fullbody', '본문이 실제 표 셀 안에 있는 마지막 행', page, bottom - 20)] }] : []),
    ],
  } };
}
function footer(page: number): SourceBlock {
  return paragraph('footer' + page, '- ' + page + ' -', page, 800, { sourceBboxPt: [286, 800, 314, 810], style: { fontSizePt: 10, align: 'center' } });
}

test('a repeated header joins consecutive pages and includes extracted body and final table notes', () => {
  const a = table('a', 1, 126, 174), b = table('b', 2), c = table('c', 3, 55, 704, true);
  const first = paragraph('first', '1 신청 및 승인 사항', 1, 190);
  const body1 = paragraph('body1', '가. 중요사항　　◯', 1, 215);
  const body2 = paragraph('body2', '나. 일반사항　◯', 1, 240);
  const next = paragraph('next', '2 다음 업무　◯', 2, 112);
  const note = paragraph('note', '㈜ 1. 처리 기준은 다음과 같다.', 3, 708);
  const note2 = paragraph('note2', '2. 기타 사항은 별도 기준에 따른다.', 3, 733);
  const blocks = [a, first, body1, body2, footer(1), b, next, footer(2), c, note, note2, footer(3)];
  const before = structuredClone(blocks);
  const plan = planPdfTableRegions(blocks, options);
  assert.equal(plan.length, 1);
  assert.deepEqual(plan[0], { tables: [a, b, c], paragraphs: [first, body1, body2, next, note, note2] });
  assert.deepEqual(blocks, before);
});

test('a new explicit subsection, changed header or changed columns starts another table region', () => {
  const a = table('a', 1), b = table('b', 2);
  const heading = paragraph('heading', '□ 부점별 전결사항표', 2, 25, { style: { fontSizePt: 15, align: 'left' } });
  assert.equal(planPdfTableRegions([a, footer(1), heading, b], options).length, 2);
  const changed = structuredClone(b);
  changed.table!.cells![0]!.paragraphs![0]!.text = '기획부';
  assert.equal(planPdfTableRegions([a, changed], options).length, 2);
  const width = structuredClone(b);
  width.table!.columnWidthsPt = [36, 330, 126];
  assert.equal(planPdfTableRegions([a, width], options).length, 2);
  assert.equal(planPdfTableRegions([a, table('later', 3)], options).length, 2);
});

test('plain prose or ordinary circle bullets after a table are not absorbed', () => {
  const a = table('a', 1);
  const prose = paragraph('prose', '이 문단은 표와 관련 없는 일반 설명이다.', 1, 120);
  const bullet1 = paragraph('bullet1', '○ 별도로 안내하는 첫 번째 내용', 1, 145);
  const bullet2 = paragraph('bullet2', '○ 별도로 안내하는 두 번째 내용', 1, 170);
  assert.deepEqual(planPdfTableRegions([a, prose, bullet1, bullet2], options), [{ tables: [a], paragraphs: [] }]);
});

test('legal articles, captions and enlarged headings stop body inference', () => {
  const a = table('a', 1), body1 = paragraph('b1', '가. 중요사항　◯', 1, 112), body2 = paragraph('b2', '나. 일반사항　◯', 1, 135);
  const boundaries = [
    paragraph('article', '제2조(다른 절차) 다음의 절차를 따른다.', 1, 160),
    paragraph('caption', '[별표 2] 새로 시작하는 표', 1, 160),
    paragraph('title', '별도 업무 처리 기준', 1, 160, { style: { fontSizePt: 15, align: 'center' } }),
  ];
  for (const boundary of boundaries) assert.deepEqual(planPdfTableRegions([a, body1, body2, boundary, paragraph('later', '다른 표 내용　◯', 1, 190)], options)[0]!.paragraphs, [body1, body2]);
});

test('body expansion requires a column-label header and at least three columns', () => {
  const a = table('a', 1), bodies = [paragraph('b1', '가. 중요사항　◯', 1, 112), paragraph('b2', '나. 일반사항　◯', 1, 135)];
  const noLabels = structuredClone(a);
  for (const c of noLabels.table!.cells!) c.paragraphs![0]!.text = '자료';
  assert.deepEqual(planPdfTableRegions([noLabels, ...bodies], options)[0]!.paragraphs, []);
  const narrow = structuredClone(a); narrow.table!.cols = 2; narrow.table!.columnWidthsPt = [200, 292];
  assert.deepEqual(planPdfTableRegions([narrow, ...bodies], options)[0]!.paragraphs, []);
});

test('uses root block order, rejects OCR tables, and never absorbs text outside the table width', () => {
  const a = table('a', 1), b1 = paragraph('b1', '가. 중요사항　◯', 1, 112, { sourceIndex: 99 }), b2 = paragraph('b2', '나. 일반사항　◯', 1, 135, { sourceIndex: 1 });
  a.sourceIndex = 100;
  const outside = paragraph('outside', '다른 열의 내용　◯', 1, 160, { sourceBboxPt: [555, 160, 590, 172] });
  assert.deepEqual(planPdfTableRegions([a, b1, b2, outside], options)[0]!.paragraphs, [b1, b2]);
  const ocr = structuredClone(a);
  for (const c of ocr.table!.cells!) c.paragraphs![0]!.sourceMethod = 'ocr';
  assert.deepEqual(planPdfTableRegions([ocr], options), []);
  assert.deepEqual(planPdfTableRegions([a], { format: 'hwp' }), []);
});
