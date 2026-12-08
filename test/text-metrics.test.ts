import test from 'node:test';
import assert from 'node:assert/strict';
import { estimateTextHeight, measureTextWidth } from '../src/text-metrics.ts';

test('uses the full cell width instead of falsely wrapping near-full Korean lines', () => {
  const line = '가'.repeat(35); // 490 pt at 14 pt; fits 500.24 pt of usable width.
  const options = { widthPt: 510.24, fontSizePt: 14 };
  assert.equal(estimateTextHeight(line, options).lineCount, 1);
  assert.equal(estimateTextHeight(line + '\n검토 결과', options).lineCount, 2);
  assert.equal(estimateTextHeight(line + '\n추가 확인', options).lineCount, 2);
  assert.ok(estimateTextHeight(line, options).heightPt < 30);
});

test('near-edge merged text reserves inset and print-rounding room', () => {
  const nearEdge='가'.repeat(35);
  assert.equal(estimateTextHeight(nearEdge,{widthPt:497}).lineCount,2);
  assert.equal(estimateTextHeight(nearEdge,{widthPt:510.24}).lineCount,1);
});

test('keeps explicit line breaks and blank lines while handling CRLF once', () => {
  assert.equal(estimateTextHeight('가\r\n나\r다\n\n라', { widthPt: 500 }).lineCount, 5);
  assert.equal(estimateTextHeight('', { widthPt: 500 }).lineCount, 1);
  assert.equal(estimateTextHeight('가\n', { widthPt: 500 }).lineCount, 2);
});

test('preserves Latin word boundaries and splits long words only when necessary', () => {
  const measureText = (text: string) => [...text].length * 10;
  const options = { widthPt: 60, horizontalPaddingPt: 0, measureText };
  assert.equal(estimateTextHeight('AB CD EF', options).lineCount, 2);
  assert.equal(estimateTextHeight('ABCDEFGHIJKLM', options).lineCount, 3);
  assert.equal(estimateTextHeight('AB     ', options).lineCount, 1);
});

test('keeps surrogate pairs, combining sequences and joined emoji together', () => {
  const received: string[] = [];
  const measureText = (text: string) => {
    received.push(text);
    assert.ok(!/[\uD800-\uDBFF]$/.test(text));
    assert.ok(!/^[\uDC00-\uDFFF]/.test(text));
    return [...new Intl.Segmenter('ko', { granularity: 'grapheme' }).segment(text)].length * 10;
  };
  assert.equal(estimateTextHeight('😀👨‍👩‍👧‍👦e\u0301', { widthPt: 20, horizontalPaddingPt: 0, measureText }).lineCount, 2);
  assert.ok(received.some(value => value.includes('👨‍👩‍👧‍👦')));
});

test('distinguishes narrow and wide ASCII letters and exposes measurement limitations', () => {
  assert.ok(measureTextWidth('WWW') > measureTextWidth('iii') * 2);
  assert.equal(measureTextWidth('가'), 14);
  assert.equal(measureTextWidth('가\n나다'), 28);
  assert.equal(estimateTextHeight('text', { widthPt: 100, fontName: 'Unknown Font' }).profile, 'generic-approximation/1');
  assert.equal(estimateTextHeight('text', { widthPt: 100, fontName: 'Unknown Font' }).warnings.length, 1);
});

test('allows calibrated line height and padding and rejects invalid measurements', () => {
  assert.equal(estimateTextHeight('가\n나', { widthPt: 100, fontSizePt: 10, lineHeightMultiplier: 1.5, paddingPt: 4 }).heightPt, 34);
  assert.throws(() => estimateTextHeight('a', { widthPt: 0 }), /width/);
  assert.throws(() => estimateTextHeight('a', { widthPt: 100, fontSizePt: 0 }), /font/);
  assert.throws(() => estimateTextHeight('a', { widthPt: 100, measureText: () => NaN }), /measured/);
});
