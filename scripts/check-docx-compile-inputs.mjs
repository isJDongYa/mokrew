import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { originalDocxXmlPartBytes } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js');
const hash=b=>createHash('sha256').update(b).digest('hex');

export const copy=resources=>new Map(Array.from(resources,([path,data])=>[path,Buffer.from(data)]));
const manifest=resources=>hash(JSON.stringify(Array.from(resources,([path,data])=>[path,hash(data)]).sort(([a],[b])=>a.localeCompare(b))));
export function capture(s){
  const ast=s.ast(),revision=s.state().revision,resources=new Map();
  assert.ok(Object.isFrozen(ast));
  const xml=new Map(ast.xmlParts.map(part=>[part.path,part]));
  // No workbook edit is part of these scenarios; never feed a regenerated
  // child workbook back into a parent compilation.
  assert.ok(!ast.embeddedWorkbooks?.some(w=>w.seed||w.changes.length));
  for(const {path} of ast.container.parts){
    const part=xml.get(path);
    if(part?.modified)continue;
    const data=part?originalDocxXmlPartBytes(part):s.readPart(path);
    assert.ok(data,'missing input bytes '+path);
    resources.set(path,Buffer.from(data));
  }
  assert.equal(s.ast(),ast);
  assert.equal(s.state().revision,revision);
  return {ast,revision,resources,xml};
}
export function independent(captured){
  const {ast,resources}=captured;
  const snapshot=manifest(resources);
  const inputs=Array.from({length:4},()=>copy(resources));
  const orders=['incremental','full','full','incremental'];
  const bytes={};
  const hashes=orders.map((mode,i)=>{
    const input=inputs[i];
    assert.equal(manifest(input),snapshot);
    const compiled=compileDocxArchive(ast,input,mode);
    assert.equal(manifest(input),snapshot);
    if(bytes[mode]){
      assert.equal(hash(compiled),hash(bytes[mode]),mode+' depends on the compiler order');
    }else bytes[mode]=compiled;
    return hash(compiled);
  });
  assert.equal(manifest(resources),snapshot);
  return {snapshot,orders,hashes,bytes};
}
