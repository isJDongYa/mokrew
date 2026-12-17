// Query a generated acceptance index without executing any document commands.
// node scripts/docx-evidence.mjs tmp/docx-core/<run>/by-id.json 087
// node scripts/docx-evidence.mjs tmp/docx-core/<run>/by-id.json --check
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const [, , path, requested] = process.argv;
if (!path || !requested) throw new Error('Expected the path to by-id.json and a DOCX-K number or --check');
const index = JSON.parse(readFileSync(resolve(path),'utf8'));
const ids = Object.keys(index.items);
const checked = new Set();
function verify(key) {
  const item=index.items[key];
  if (!item || !item.status || !item.expected || !Array.isArray(item.tests)) throw new Error('Incomplete entry '+key);
  if (item.status==='通过' && (!item.tests.length || !item.result)) throw new Error('Missing acceptance evidence '+key);
  for (const name of item.tests) {
    const suite=index.suites[name];
    if (!suite || (item.status==='通过' && suite.status!==0)) throw new Error('Invalid evidence '+key+' '+name);
    if (checked.has(name)) continue;
    for (const file of [suite.log,suite.script,suite.trace,suite.entry].filter(Boolean)) {
      if(!existsSync(file))throw new Error('Missing evidence '+file);
    }
    if (suite.scriptSha256 && createHash('sha256').update(readFileSync(suite.script)).digest('hex')!==suite.scriptSha256)
      throw new Error('Test changed after acceptance '+suite.script);
    checked.add(name);
  }
  return item;
}

if (requested==='--check') {
  if(ids.length!==268)throw new Error('Expected 268 check-list entries');
  for(let id=1;id<=268;id++)verify('DOCX-K-'+String(id).padStart(3,'0'));
  console.log('Verified',ids.length,'entries,',checked.size,'test references');
} else {
  const match=/^(?:DOCX-K-)?(\d{1,3})$/iu.exec(requested);
  if(!match)throw new Error('Expected a DOCX-K number');
  const key='DOCX-K-'+match[1].padStart(3,'0');
  const item=verify(key);
  const tests=item.tests.map(name=>{
    const {assertions,...suite}=index.suites[name];
    const targeted=assertions?.filter(line=>[...line.matchAll(/DOCX-K-(\d{3}(?:\/\d{3})*)/gu)]
      .some(m=>m[1].split('/').includes(key.slice(-3))));
    return {name,...suite,assertions:targeted?.length?targeted:assertions};
  });
  console.log(JSON.stringify({id:key,...item,tests,samples:index.samples,sourceHashes:index.sourceHashes,
    workingDirectory:index.workingDirectory,commands:index.commands},null,2));
}
