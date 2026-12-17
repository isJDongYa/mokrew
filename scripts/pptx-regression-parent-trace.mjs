// Historical test-only observer. Runtime files are never modified on disk.
import { registerHooks } from 'node:module';
import { createHash } from 'node:crypto';
import { writeFileSync, existsSync, appendFileSync } from 'node:fs';
import { join, basename } from 'node:path';

const out = process.env.MOKREW_PPTX_PARENT_TRACE;
const sources = new WeakMap();
const hash = value => createHash('sha256').update(value).digest('hex');
function snapshot(value) {
  const key = hash(value);
  const file = join(out,key+'.pptx');
  if (!existsSync(file)) writeFileSync(file,value);
  return key;
}
globalThis.__presentationParent = {
  open(ast, name, source) {
    sources.set(ast,{ file:basename(name), input:source, commands:[] });
  },
  edit(ast, previous, command) {
    const origin = sources.get(previous);
    if (!origin) return;
    const list = command.kind==='document.batch' ? command.commands.map(item=>item.kind) : [command.kind];
    sources.set(ast,{...origin,commands:[...origin.commands,...list]});
  },
  artifact(name,bytes) {
    appendFileSync(join(out,'parents.jsonl'),JSON.stringify({ artifact:name,hash:hash(bytes) })+'\n');
  },
  save(ast, bytes, fallback) {
    const parent = sources.get(ast);
    appendFileSync(join(out,'parents.jsonl'),JSON.stringify({
      file:parent?.file, commands:parent?.commands ?? [], parent:snapshot(parent ? parent.input : fallback()),
      hash:hash(bytes), fallback:!parent,
    })+'\n');
  },
};

registerHooks({
  load(url,context,next) {
    const result = next(url,context);
    const testFile = /\/scripts\/check-(?:document-checklists|pptx-lifecycle|pptx-package-editing)\.mjs$/.test(url);
    if (!testFile && !url.endsWith('/pptxRuntime/session.js') && !url.endsWith('/pptxRuntime/compiler/package.js')) return result;
    let source = result.source.toString();
    const after = (token, expr) => {
      if (!source.includes(token)) throw new Error('Unexpected PPTX runtime snapshot. Missing '+token);
      source = source.replace(token, token+'\n'+expr);
    };
    if (testFile) {
      const method = url.endsWith('lifecycle.mjs') ? 'evidence' : url.endsWith('editing.mjs') ? 'artifact' : 'writeResult';
      after('function '+method+'(name, bytes) {', 'globalThis.__presentationParent.artifact(name,bytes);');
      if (method==='artifact') {
        const token='const preserved = compilePptxArchive(untouchedCoverage.ast, source);';
        if (!source.includes(token)) throw new Error('Unknown signature coverage test');
        source = source.replace(token,"globalThis.__presentationParent.edit(untouchedCoverage.ast,initial,{kind:'presentation.setCustomProperty'});\n"+token);
      }
    } else if (url.endsWith('/session.js')) {
      after('let documentAst = freezePptxSnapshot(initialAst);','globalThis.__presentationParent.open(documentAst,filePath,input);');
      after('documentAst = candidate.ast;', 'globalThis.__presentationParent.edit(documentAst,before.ast,command);');
    } else after('verifyPptxArchive(archive.bytes, entries);',
      'globalThis.__presentationParent.save(ast,archive.bytes,()=>writeOoxmlArchive(originalEntries));');
    return {...result,source};
  },
});
