import assert from 'node:assert/strict';

export async function checkWindowHeaders(evaluate) {
  const headers = await evaluate(`Array.from(document.querySelectorAll('.dock'), dock => ({
    window: dock.dataset.window,
    height: dock.querySelector('.tabrow, .navigator-head')?.getBoundingClientRect().height
  }))`);
  assert.ok(headers.length, 'expected at least one visible workbench window');
  for (const header of headers) assert.equal(header.height, 34, header.window + ' should use the shared workbench header height');
}
