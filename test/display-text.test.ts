import test from 'node:test';
import assert from 'node:assert/strict';
import {getDisplayText} from '../src/display-text.ts';

test('display edits retain original text while composing numbering in source coordinates', () => {
  const unit = Object.freeze({body_text:'   본문 😀\n둘째',displayEdits:[{offset:0,deleteCount:3,text:''}],displayInsertions:[{offset:0,text:'1. '},{offset:9,text:'가. '}]});
  assert.equal(getDisplayText(unit),'1. 본문 😀\n가. 둘째');
  assert.equal(unit.body_text,'   본문 😀\n둘째');
  assert.equal(getDisplayText({body_text:'변경 없는 문단'}),'변경 없는 문단');
});

test('invalid and overlapping display edits fail instead of damaging source mapping', () => {
  assert.throws(() => getDisplayText({body_text:'😀',displayEdits:[{offset:1,deleteCount:1,text:''}]}),/UTF-16/);
  assert.throws(() => getDisplayText({body_text:'abc',displayEdits:[{offset:0,deleteCount:4,text:''}]}),/Invalid/);
  assert.throws(() => getDisplayText({body_text:'abcd',displayEdits:[{offset:0,deleteCount:3,text:''},{offset:2,deleteCount:1,text:''}]}),/Overlapping/);
  assert.throws(() => getDisplayText({body_text:'abcd',displayEdits:[{offset:0,deleteCount:3,text:''}],displayInsertions:[{offset:1,text:'x'}]}),/inside removed/);
});
