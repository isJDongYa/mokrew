// Reopen both sides of each previously recorded External no-edit handoff.
// Read-only engine check. No office automation and no unsaved fixture edits.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { readFileSync, writeFileSync } from 'node:fs';
import { gzipSync } from 'node:zlib';

const [manifest, destination, mode] = process.argv.slice(2);
const strict = mode === 'all-pages';
assert(strict || mode === undefined);
assert(manifest && destination, 'Expected a JSON map of {source,external,sha:[old,new],slides} and new output.json.gz');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const audit = { tree: readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(), records: {} };
const pairs = JSON.parse(readFileSync(manifest,'utf8'));
for (const [id, pair] of Object.entries(pairs)) {
  const files = [pair.source, pair.external], bytes = files.map(file => readFileSync(file));
  assert.deepEqual(bytes.map(sha), pair.sha, id);
  const docs = [];
  const row = audit.records[id] = { source: basename(pair.source), sha: pair.sha, slides: pair.slides };
  try {
    for (const [i, file] of files.entries()) {
      try {
        const doc = createPptxDocumentSession(file, bytes[i]);
        docs.push(doc);
        assert.equal(doc.ast().presentation.slides.length, pair.slides);
      } catch (error) {
        if (i === 0 || docs.length !== 1) throw error;
        row.externalReadError = String(error.message).split('\n')[0].slice(0,300);
      }
    }
    if (docs.length !== 2) {
      console.log(id, 'External input rejected');
      continue;
    }
    const [original, external] = docs;
    function compare(current, base, query = {}) {
      const result = current.compare({ against: { id: 'other' }, limit: 100, ...query }, false, base);
      assert.equal(result.revision, 0);
      const { differences, counts } = result.pptx;
      assert.equal(differences.total, Object.values(counts).reduce((x,y) => x+y,0));
      assert.equal(differences.items.length, Math.min(100, differences.total));
      assert(!differences.items.some(item => item.restore), id);
      const firstPageSha = sha(JSON.stringify(differences.items));
      if (!strict) return { total: differences.total, counts, firstPageSha };
      const selected = query.page ? current.ast().presentation.slides[query.page - 1].id : undefined;
      if (selected) assert.equal(result.pptx.slideId, selected);
      const rows = [...differences.items];
      while (rows.length < differences.total) {
        const next = current.compare({ against: { id: 'other' }, ...query, offset: rows.length, limit: 100,
          snapshot: result.pptx.current.snapshot, baselineSnapshot: result.pptx.baseline.snapshot }, false, base);
        assert.deepEqual(next.pptx.counts, counts);
        assert.equal(next.pptx.differences.offset, rows.length);
        assert(next.pptx.differences.items.length);
        rows.push(...next.pptx.differences.items);
      }
      assert.equal(rows.length, differences.total);
      assert(!rows.some(item => item.restore));
      if (selected) {
        for (const item of rows) {
          assert.equal(item.slideId, selected, id + ' page ' + query.page + ' scope ' + item.kind);
          assert.notEqual(item.kind, 'presentation');
        }
      }
      return { total: differences.total, counts, firstPageSha, allPagesSha: sha(JSON.stringify(rows)),
        pagesRead: Math.max(1, Math.ceil(rows.length / 100)) };
    }
    for (const doc of docs) assert.equal(compare(doc, doc).total, 0, id);
    row.forward = compare(external, original);
    row.reverse = compare(original, external);
    if (strict) assert.equal(row.forward.total, row.reverse.total, id);
    const sample = strict ? Array.from({length: pair.slides}, (_,i) => i+1) : [...new Set([1, pair.slides])];
    row.isolation = [];
    for (const page of sample) {
      const result = compare(external, original, {page});
      row.isolation.push({page, ...result});
    }
    console.log(id, row.forward.total, row.reverse.total, row.forward.counts.extension ?? 0,
      row.isolation.map(p => p.counts.presentation ?? 0).join('/'));
  } finally {
    for (const doc of docs) doc.close();
    assert.deepEqual(files.map(file => sha(readFileSync(file))), pair.sha, id);
  }
}
writeFileSync(destination,gzipSync(JSON.stringify(audit)),{flag:'wx'});

