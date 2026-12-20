import assert from 'node:assert/strict';

export function checkedEdit(doc,edit) {
  const base=doc.ast();
  assert.equal(doc.apply(edit).changed,true);
  const changed=doc.ast();
  doc.undo();
  assert.equal(doc.ast(),base);
  doc.redo();
  assert.equal(doc.ast(),changed);
  return changed;
}
