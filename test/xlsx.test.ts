import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';
import { readFileSync, mkdtempSync, rmSync, writeFileSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import { convertDocument, renderXlsx } from '../src/index.ts';
import type { DocumentSource } from '../src/types.ts';

const root = fileURLToPath(new URL('..', import.meta.url));
const example = JSON.parse(readFileSync(new URL('../examples/basic.document.json', import.meta.url), 'utf8')) as DocumentSource;

// Read local ZIP entries independently of the production writer.
function entries(bytes: Uint8Array) {
  const data = Buffer.from(bytes), result = new Map<string, string>();
  let offset = 0;
  while (data.readUInt32LE(offset) === 0x04034b50) {
    assert.equal(data.readUInt16LE(offset + 6) & 8, 0);
    assert.equal(data.readUInt16LE(offset + 8), 8);
    const size = data.readUInt32LE(offset + 18);
    const nameSize = data.readUInt16LE(offset + 26), extraSize = data.readUInt16LE(offset + 28);
    const name = data.subarray(offset + 30, offset + 30 + nameSize).toString('utf8');
    const start = offset + 30 + nameSize + extraSize;
    const raw = inflateRawSync(data.subarray(start, start + size));
    assert.equal(raw.length, data.readUInt32LE(offset + 22));
    assert.ok(!result.has(name));
    result.set(name, raw.toString('utf8'));
    offset = start + size;
  }
  assert.equal(data.readUInt32LE(offset), 0x02014b50);
  assert.equal(data.readUInt32LE(data.length - 22), 0x06054b50);
  assert.equal(data.readUInt16LE(data.length - 12), result.size);
  return result;
}

test('generated workbook contains editable text, merged tables and all units', () => {
  const { layout, xlsx } = convertDocument(example);
  const parts = entries(xlsx);
  assert.equal(parts.size, 6);
  const sheet = parts.get('xl/worksheets/sheet1.xml')!;
  assert.ok(sheet.includes('=SUM(1,2)'));
  assert.doesNotMatch(sheet, /<f(?:\s|>)/);
  assert.equal((sheet.match(/t="inlineStr"/g) ?? []).length, layout.units.length);
  assert.equal((sheet.match(/<mergeCell /g) ?? []).length, layout.merges.length);
  assert.ok(sheet.includes('업무 역할 표'));
  assert.ok(sheet.includes('1. '));
  assert.ok(![...parts.keys()].some(name => /drawings|vbaProject|externalLinks/.test(name)));
  assert.deepEqual(renderXlsx(layout), xlsx);
});

test('literal text and worksheet names are escaped without becoming formulas', () => {
  const body = '=A1 & <tag> "quote" 한글 😀 _x0041_';
  const { layout } = convertDocument({ blocks: [{ id: 'literal', text: body }] });
  const parts = entries(renderXlsx(layout, { sheetName: 'A&B' }));
  assert.ok(parts.get('xl/workbook.xml')!.includes('name="A&amp;B"'));
  const sheet = parts.get('xl/worksheets/sheet1.xml')!;
  assert.ok(sheet.includes('=A1 &amp; &lt;tag&gt; &quot;quote&quot; 한글 😀 _x005F_x0041_'));
  assert.equal(layout.units[0]!.body_text, body);
  assert.throws(() => renderXlsx(layout, { sheetName: 'bad/name' }), /worksheet name/);
});

test('changed text, invalid merge plans and missing source links fail before writing', () => {
  const { layout } = convertDocument(example);
  const changed = structuredClone(layout);
  changed.units[0]!.body_text += ' changed';
  assert.throws(() => renderXlsx(changed), /checksum mismatch/);
  const overlap = structuredClone(layout);
  overlap.sheet.merges.push({ ...overlap.sheet.merges[0]! });
  assert.throws(() => renderXlsx(overlap), /Overlapping/);
  const missing = structuredClone(layout);
  const cell = missing.sheet.cell_records.find(cell => cell[2] === 'text')!;
  cell[6] = 'does-not-exist';
  assert.throws(() => renderXlsx(missing), /document unit/);
});

test('CLI produces XLSX and layout, refuses accidental overwrite, and supports explicit replacement', () => {
  const temp = mkdtempSync(path.join(tmpdir(), 'doc2excel-test-'));
  try {
    const source = path.join(temp, 'input.json'), output = path.join(temp, 'output.xlsx'), layout = path.join(temp, 'layout.json');
    writeFileSync(source, JSON.stringify(example));
    const run = (args: string[]) => spawnSync(process.execPath, ['src/cli.ts', ...args], { cwd: root, encoding: 'utf8' });
    const args = [source, '--output', output, '--layout', layout];
    const first = run(args);
    assert.equal(first.status, 0, first.stderr);
    entries(readFileSync(output));
    assert.equal(JSON.parse(readFileSync(layout, 'utf8')).format, 'doc2excel-layout/1');
    const before = readFileSync(output);
    const second = run(args);
    assert.equal(second.status, 1);
    assert.match(second.stderr, /already exists/);
    assert.deepEqual(readFileSync(output), before);
    const forced = run([...args, '--force']);
    assert.equal(forced.status, 0, forced.stderr);
    assert.equal(run(['--help']).status, 0);
    const bad = path.join(temp, 'bad.json');
    writeFileSync(bad, '{"blocks":[]}');
    const badOutput = path.join(temp, 'bad.xlsx');
    assert.equal(run([bad, '--output', badOutput]).status, 1);
    assert.equal(existsSync(badOutput), false);
  } finally {
    rmSync(temp, { recursive: true, force: true });
  }
});
