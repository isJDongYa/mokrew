import {createHash} from 'node:crypto';
import {strict as assert} from 'node:assert';
import {readFileSync as read,writeFileSync as write,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const out=resolve(process.argv[2]);
const root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx');
const sha=b=>createHash('sha256').update(b).digest('hex');
const artifacts={};
for(const [kind,phase,part] of [
  ['chart','visible','xl/drawings/drawing1.xml'],
  ['table','renamed','xl/tables/table1.xml'],
]){
  const source=kind+'-visual-'+phase+'-incremental.xlsx',from=read(join(out,source));
  const entries=unzipSync(from);
  const fixed='{C4297D3F-7809-46E9-B811-8CCBE307C15A}';
  const xml=strFromU8(entries[part]);
  const identifiers=xml.match(/id="\{[0-9A-F-]{36}\}"/gu);
  assert.equal(identifiers?.length,1);
  entries[part]=strToU8(xml.replace(identifiers[0],'id="'+fixed+'"'));
  const buffer=zipSync(entries,{level:5,mtime:new Date(2026,0,1)});
  const name='arch07-'+kind+'-'+sha(buffer).slice(0,12)+'.xlsx';
  if(existsSync(join(root,name)))assert.equal(sha(read(join(root,name))),sha(buffer));
  else if(process.argv.includes('--publish'))write(join(root,name),buffer,{flag:'wx'});
  artifacts[kind]={source,from:sha(from),name,original:sha(buffer)};
}
write(join(out,'fixtures.json'),JSON.stringify(artifacts,null,2));
console.log(Object.values(artifacts).map(v=>v.name));
