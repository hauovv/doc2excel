import type {DisplayEdit, DisplayInsertion} from './types.ts';

interface DisplaySource {
  body_text: string;
  displayInsertions?: DisplayInsertion[];
  displayEdits?: DisplayEdit[];
}

/** Resolve presentation edits without changing canonical text or its checksum. */
export function getDisplayText(unit: DisplaySource): string {
  const body = unit.body_text;
  const edits = [
    ...(unit.displayEdits ?? []).map(edit => ({...edit})),
    ...(unit.displayInsertions ?? []).map(edit => ({...edit, deleteCount: 0})),
  ].map((edit, index) => ({...edit, index}));
  const boundary = (offset: number): boolean => {
    const a = body.charCodeAt(offset - 1), b = body.charCodeAt(offset);
    return !(a >= 0xd800 && a <= 0xdbff && b >= 0xdc00 && b <= 0xdfff);
  };
  for (const edit of edits) {
    if (!Number.isInteger(edit.offset) || !Number.isInteger(edit.deleteCount)
      || edit.offset < 0 || edit.deleteCount < 0 || edit.offset + edit.deleteCount > body.length
      || typeof edit.text !== 'string' || !boundary(edit.offset) || !boundary(edit.offset + edit.deleteCount)) {
      throw new Error('doc2excel: Invalid display edit or UTF-16 boundary.');
    }
  }
  const deletions = edits.filter(edit => edit.deleteCount > 0).sort((a, b) => a.offset - b.offset);
  for (let i = 1; i < deletions.length; i++) {
    if (deletions[i]!.offset < deletions[i - 1]!.offset + deletions[i - 1]!.deleteCount) {
      throw new Error('doc2excel: Overlapping display edits.');
    }
  }
  for (const edit of edits.filter(edit => !edit.deleteCount)) {
    if (deletions.some(deletion => edit.offset > deletion.offset && edit.offset < deletion.offset + deletion.deleteCount)) {
      throw new Error('doc2excel: Display insertion falls inside removed text.');
    }
  }
  edits.sort((a, b) => b.offset - a.offset || b.deleteCount - a.deleteCount || b.index - a.index);
  let displayed = body;
  for (const edit of edits) displayed = displayed.slice(0, edit.offset) + edit.text + displayed.slice(edit.offset + edit.deleteCount);
  return displayed;
}
