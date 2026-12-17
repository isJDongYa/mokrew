// Verify that the native-panel performance control differs only in the
// occupied-target early return. Never modify either build or any source.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';

const [control,candidate]=process.argv.slice(2);
assert.ok(control&&candidate,'Expected two independently built trees');
const load=(folder,name)=>readFileSync(join(folder,name),'utf8');
const builds=[control,candidate].map(folder=>{
  const id=load(folder,'tree-lock.sha256').trim();
  const lock=JSON.parse(load(folder,'tree-lock.json'));
  const read=name=>{
    const content=load(folder,name);
    assert.equal(createHash('sha256').update(content).digest('hex'),lock.materials[name],name);
    return content;
  };
  return {id,materials:lock.materials,read};
});
const [a,b]=builds;
const entries=Object.keys(a.materials);
assert.deepEqual(Object.keys(b.materials),entries);
const differences=entries.filter(key=>a.materials[key]!==b.materials[key]);
const file=name=>'node_modules/@mokrew/growth.'+name;
const host=file('documents/dist/documents.js'),comment=file('computer/dist/native.js');
assert.deepEqual(differences.filter(x=>x!==comment),[host,host+'.map']);
if(differences.includes(comment)){
  const normalize=content=>content.replace(/^\/\/ dist\/\.install-[\w-]+\/node_modules\/@mokrew\/growth\.computer\/dist\/native\.js\n/u,'');
  assert.equal(normalize(a.read(comment)),normalize(b.read(comment)));
}
const after=b.read(host);
const insert=after.match(/^( {8}\/\/ The target and the editing session[^\n]*\n(?: {8}\/\/[^\n]*\n){2} {8}if \(entry\.format === 'pptx' && entry\.mode === 'edit' && path !== entry\.path && this\.files\.existsSync\(path\)\) \{\n {12}throw new Error\('另存目标已存在'\);\n {8}\}\n)/mu);
assert.ok(insert,'Expected scoped occupancy check');
assert.equal(after.replace(insert[1],''),a.read(host));
const same=['desktop/assets/desktop-preload.cjs','desktop/dist/desktop.js','web/dist/ui/path-picker.js','web/dist/ui/web.js',
  'document.pptx/dist/engine/pptxRuntime/session.js'].map(file);
for(const name of same)assert.equal(a.read(name),b.read(name));
const hashes=names=>Object.fromEntries(names.map(name=>[name,builds.map(build=>build.materials[name])]));
console.log(JSON.stringify({before:a.id,after:b.id,files:entries.length,differences:hashes(differences),
  added:insert[1].trimEnd().split('\n'),same:hashes(same)},null,2));
