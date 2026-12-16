import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {loadIsoCatalog} from './check-docx-iso-catalog.mjs';
const out=resolve(process.argv[2]),archives=resolve(process.argv[3]);
const {validateOoxmlSchema,expected,digest}=await loadIsoCatalog(out,archives);
const source=JSON.parse(readFileSync(join(out,'links.json')));
const comparisons=[];
for(const {label,family,part,hash,good,xml} of source.schema.filter(x=>x.xml)){
  const bytes=Buffer.from(xml);
  assert.equal(createHash('sha256').update(bytes).digest('hex'),hash);
  const result=validateOoxmlSchema(new Map([[part,bytes]]),[{path:part,contentType:'application/xml'}],family);
  const removed=family==='strict'&&label.endsWith(' decimalFullWidth2');
  assert.equal(result.checkedParts,1);assert.equal(result.invalidParts,Number(!good||removed),family+' '+label);
  comparisons.push({label,family,part,hash,ecma:good,iso:!result.invalidParts,issues:result.issues});
}
assert.equal(comparisons.length,384);assert.equal(comparisons.filter(x=>x.ecma!==x.iso).length,3);
writeFileSync(join(out,'number-format-iso.json'),JSON.stringify({sourceBuild:source.build,
  build:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),validator:digest,expected,comparisons},null,2)+'\n');
console.log(comparisons.length,'number format comparisons');
