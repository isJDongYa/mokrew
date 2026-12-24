/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { engine, fixtures, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const {readPdfAgentSignatures:signatures}=await engine('document/pdfAgentAst');
const {inspectPdfSignatures:inspect}=await engine('document/pdfSignatureInspection');
const cases=[
  ['archive-timestamps','pdf17-irs-f1040-2026-reader-rights',1],
  ['archive-timestamps','pdf17-pades-dss-vri-validated-time',2],
  ['archive-timestamps','pdf20-docmdp-archive-timestamp',2],
  ['archive-timestamps','pdf20-dss-vri-trusted-time',2],
  ['timestamp-provenance','pdf20-docmdp-archive-build-provenance',2],
  ['legacy-signatures','pdf17-rsa-cert-array-sha256',1],
  ['legacy-signatures','pdf17-rsa-cert-single-sha1',1],
  ['legacy-signatures','pdf17-pkcs7-encapsulated-sha1',1],
];
for(const [dir,base,count] of cases)test('PDF-K-222 offline archive '+base,async()=>{
  const file='arlington-'+dir+'/'+base+'.pdf';
  const bytes=sample(file),ast=parse(bytes);
  const report=await signatures(ast,{scope:'signatures'},{});
  const rows=report.items.filter(row=>row.integrity!=='unsigned');
  assert.equal(rows.length,count);
  assert.equal(report.network,'offline');
  assert.equal(report.source.sha256,sha(bytes));
  assert.ok(rows.every(row=>row.integrity==='valid'&&row.rangeStatus==='covered'));
  const legacy=dir==='legacy-signatures';
  const trustAnchors=[sample('arlington-'+dir+'/fixture-'+(legacy?'legacy':'archive')+'-root.pem').toString('utf8')];
  const anchored=await inspect(ast.model,{trustAnchors});
  if(!base.includes('irs-')){
    assert.equal(anchored.entries[0].trust,'trusted');
    if(count===2)assert.equal(anchored.entries[1].timestamp.status,'trusted');
  }
  const changed=Buffer.from(bytes);
  const header=changed.toString('latin1',0,40);
  const mark=header.indexOf('%',6);
  assert.ok(mark>=0&&mark+1<40);
  changed[mark+1]^=1;
  const altered=await signatures(parse(changed),{scope:'signatures'},{});
  assert.ok(altered.items.filter(r=>r.integrity==='invalid').length===count);
  save(base,{file,sha:sha(bytes),rows:rows.map(r=>[r.subFilter,r.integrity,r.revision]),changed:altered.items.map(r=>r.integrity)});
});

test('PDF-K-222 Separate the structure tree replacement from the labels painted on the plan',()=>{
  const {name,sha256}=JSON.parse(readFileSync(new URL('./support/public.json',import.meta.url))).find(v=>v.key==='survey');
  const bytes=sample(name);
  assert.equal(sha(bytes),sha256);
  const ast=parse(bytes);
  const expected=JSON.parse(execFileSync(verifier,['-c',`
import sys,json,pikepdf as p,pymupdf as m
def collect(node):
 if isinstance(node,p.Array):
  for x in node: yield from collect(x)
 if isinstance(node,p.Dictionary):
  if '/ActualText' in node:yield [str(node.S),str(node.ActualText)]
  if '/K' in node: yield from collect(node.K)
with p.open(sys.argv[1],attempt_recovery=False) as d,m.open(sys.argv[1]) as ref:
 fig,=list(collect(d.Root.StructTreeRoot))
 print(json.dumps([fig[0],''.join(fig[1].split()),''.join(ref[0].get_text().split())]))
`,join(fixtures,name)]));
  const logical=read(ast,{page:1,scope:'text'}).items;
  assert.equal(logical.length,1);
  const text=logical[0].text.replace(/\s/gu,'');
  assert.deepEqual(expected,['/Figure',text,text]);
  const visible=read(ast,{page:1,scope:'text',order:'drawing',limit:10});
  assert.ok(visible.items.length>1&&!visible.items[0].actualText);
  save('plan',{name,sha256,logical:text.length,logicalHash:sha(text),kind:expected[0],physicalLabels:true});
});
