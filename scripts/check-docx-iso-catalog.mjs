// Load in a fresh process. The XML validator caches resources by catalog
// path. The installed schema bundle must remain byte-identical.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {cpSync,mkdirSync,mkdtempSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function loadIsoCatalog(out,archives){
  const stage=mkdtempSync(join(out,'iso-'));
  const sources='dist/tree/node_modules/@mokrew/document';
  const validator='dist/opc/ooxml/schemaValidation.js';
  cpSync(join(sources,'dist/opc'),join(stage,'dist/opc'),{recursive:true});
  const asset=join(stage,'assets/ooxml-schemas');
  mkdirSync(asset,{recursive:true});
  const expected={Strict:'5eb6200de11595c3e9c75d40261773475342ca368286af380a60914eb2e724b0',
    Transitional:'734d2acb903c1a4b625dbce8c22ef8e8fc329c16cd9e6dde8cb79a9ccbd484f2'};
  for(const [family,digest] of Object.entries(expected)){
    const filename='OfficeOpenXML-XMLSchema-'+family+'.zip';
    const bytes=readFileSync(join(archives,filename));
    assert.equal(sha(bytes),digest);
    writeFileSync(join(asset,filename),bytes);
  }
  const {validateOoxmlSchema}=await import(pathToFileURL(join(stage,validator)));
  return {validateOoxmlSchema,expected,digest:sha(readFileSync(join(stage,validator)))};
}
