// node scripts/check-pptx-repro.mjs <pptx fixture directory> <previous .../pptxRuntime/session.js> <local evidence directory>
// Operates only on the synthetic 113 fixture. Keep the unrestricted input and
// previous build local. The small case can be recreated directly from code.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const [fixtures, previous, output] = process.argv.slice(2).map(p => resolve(p));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const digest = data => createHash('sha256').update(data).digest('hex');
const { createPptxDocumentSession: baseline } = await import(pathToFileURL(previous));
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const source = readFileSync(join(fixtures, 'pptx-mokrew-113-adjacent-inline-equation.pptx'));
const parts = unzipSync(source);
const slide = 'ppt/slides/slide1.xml';
const xml = Buffer.from(parts[slide]).toString();
const equations = source => source.match(/<a14:m\b[\s\S]*?<\/a14:m>/gu);
const [left] = equations(xml);
const right = left.replace(/<m:sSup>[\s\S]*?<\/m:sSup>/u, '<m:r><m:t>y</m:t></m:r>');
const original = xml.replace(left, left + right);
const minimal = original.replace(/<a:p>[\s\S]*?<\/a:p>/u, '<a:p>' + right.replace('>y<','>x<') + right + '</a:p>')
  .replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>/u, '');
assert.ok(minimal.length < original.length);
mkdirSync(output, { recursive: true });
const target = { slideId: '256', shapeId: '2' };
const selector = { scope: 'math', ...target };
const values = doc => doc.preview({ view:'pptx-agent-ast', selector }).pptx.equations.items.map(item => item.text);
function check(name, page) {
  const bytes = zipSync({ ...parts, [slide]: Buffer.from(page) }, { mtime: new Date(2020, 0, 1) });
  writeFileSync(join(output, name + '.pptx'), bytes);
  const before = baseline(name + '.pptx', bytes);
  const doc = open(name + '.pptx', bytes);
  const [left, right] = values(doc);
  const command = {kind:'presentation.insertTextToken', ...target,
    token:{kind:'betweenEquations',paragraph:0,equation:0,left,right,text:' 与 '}};
  assert.equal(doc.ast().presentation.slides.length, 1);
  assert.equal(doc.ast().presentation.slides[0].elements.length, 1);
  let failure;
  try { before.apply(command); } catch (error) { failure = error.message }
  assert.match(failure, /native equation editor for a text range containing formulas/u);
  before.close();
  const initial = doc.ast();
  assert.throws(() => doc.apply({...command, token:{...command.token, right:'replaced'}}), /changed/u);
  assert.equal(initial, doc.ast());
  doc.apply(command);
  assert.throws(() => doc.apply(command), /changed/u);
  const emitted = doc.serialize({archiveMode:'full'});
  doc.close();
  const after = open('reopened.pptx',emitted);
  assert.deepEqual(values(after), [left,right]);
  const paragraph = after.ast().presentation.slides[0].elements[0].textBody.paragraphs[0];
  assert.ok(paragraph.runs.map(r=>r.text).join('').includes(left+' 与 '+right));
  assert.deepEqual(equations(Buffer.from(unzipSync(emitted)[slide]).toString()), equations(page));
  after.close();
  writeFileSync(join(output, name + '-fixed.pptx'), emitted);
  return { name, input:digest(bytes), pageBytes:Buffer.byteLength(page), selector, command, failure,
    result:'reopened with original native equations and one new run', output:digest(emitted),
    controls:['changed neighbor rejected without mutation','duplicate insertion rejected'] };
}
const report = { id:'K236', regression:'K166', firstFailure:'editor / adjacent native math boundary',
  build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(), previousSession:digest(readFileSync(previous)),
  previousEditor:digest(readFileSync(join(previous,'../editor/textRange.js'))), source:digest(source),
  cases:[check('adjacent',original),check('minimal',minimal)] };
writeFileSync(join(output,'repro.json'),JSON.stringify(report,null,2)+'\n');
console.log('Reproduced the previous editor failure in both cases. Positive, stale and repeated insertion checks passed.');
