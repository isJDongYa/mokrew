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
import { raster, environmentBonds } from './support/raster.mjs';
import { sample, parse, read, engine, sha, out, save, fixtures, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';

const {readPdfAgentSignatures:signatures}=await engine('document/pdfAgentAst');
const samples=JSON.parse(readFileSync(new URL('./support/public.json',import.meta.url)));
const canonical=s=>s.normalize('NFC').replace(/\s/gu,'').toLowerCase();
assert.equal(samples.length,12);
assert.equal(new Set(samples.map(row=>row.key)).size,samples.length);
for(const [group,total] of [['public',8],['holdout',4]]) {
  const match=samples.filter(row=>row.group===group);
  assert.equal(match.length,total);
  for(const entry of match) test('PDF-K-222 '+group+' '+entry.name,async()=>{
    const {key,name,expected:e}=entry;
    const bytes=sample(name);
    assert.equal(sha(bytes),entry.sha256);
    const observation={name,key,group,sha256:entry.sha256,expected:e,errors:{}};
    async function task(label,fn){
      try{await fn();}
      catch(error){observation.errors[label]=String(error.message??error).slice(0,196);}
    }
    let ast;
    await task('open',()=>{
      ast=parse(bytes);
      const report=read(ast,{scope:'overview',limit:1});
      observation.pages=report.pageCount;
      observation.revisions=report.syntax.revisionCount;
      assert.equal(observation.pages,e.pages);
      assert.equal(observation.revisions,e.versionCount);
    });
    if(ast) {
      const query=(scope,params)=>read(ast,{scope,...params},{environmentBonds});
      await task('text',()=>{
        let offset=0,text='';
        do {
          const result=query('text',{page:1,order:'drawing',limit:100,offset});
          text+=result.items.map(item=>item.text).join('');
          offset=result.nextOffset;
          if(!result.items.length&&offset)throw Error('non-advancing text query');
        }while(offset&&offset<10000);
        observation.chars=canonical(text).length;
        observation.hit=canonical(text).includes(canonical(e.term));
        assert.equal(observation.hit,true);
      });
      await task('size',()=>{
        const a=query('page',{page:1});
        const z=query('page',{page:e.pages});
        observation.size=[a.width,a.height];
        observation.last=z.page;
        assert.equal(z.page,e.pages);
        assert.ok(Math.abs(a.width-e.width)<.1 && Math.abs(a.height-e.height)<.1);
      });
      await task('paint',async()=>{
        const bitmap=await raster(name,ast,1,1);
        const picture=join(out,key+'.png');
        writeFileSync(picture,bitmap);
        observation.png=sha(bitmap);
        observation.comparison=JSON.parse(execFileSync(verifier,['-c',`
from PIL import Image,ImageChops
import pymupdf as m,sys,json
with m.open(sys.argv[1]) as pdf:
 a=pdf[0].get_pixmap()
 original=Image.frombytes('RGB',(a.width,a.height),a.samples)
 app=Image.open(sys.argv[2]).convert('RGBA')
 result=Image.new('RGB',app.size,'white')
 result.paste(app,mask=app.getchannel('A'))
 assert max(abs(i-j) for i,j in zip(result.size,original.size))<=1
 w,h=map(min,zip(result.size,original.size))
 delta=ImageChops.difference(original.crop((0,0,w,h)),result.crop((0,0,w,h)))
 peak=ImageChops.lighter(ImageChops.lighter(delta.getchannel('R'),delta.getchannel('G')),delta.getchannel('B'))
 print(json.dumps(dict(width=w,height=h,ink=sum(result.convert('L').histogram()[:225]),different=sum(peak.histogram()[33:]),total=w*h)))
`,join(fixtures,name),picture],{encoding:'utf8'}));
        assert.ok(observation.comparison.ink>100);
      });
      if(e.signatures.length) await task('signatures',async()=>{
        const report=await signatures(ast,{scope:'signatures'},{});
        observation.signatures=report.items.map(({integrity,trust,revision,revisionEnd})=>({integrity,trust,revision,revisionEnd}));
        assert.equal(report.network,'offline');
        assert.equal(report.items.filter(r=>r.integrity!=='unsigned').length,e.signatures.length);
        assert.ok(report.items.some(r=>r.integrity==='valid'));
        if(key==='register'){
          const [sig]=report.items;
          assert.equal(sig.rangeStatus,'covered');
          assert.equal(sig.revision,e.versionCount);
          assert.equal(sig.trust,'expired');
          const [offset,length,end,count]=sig.byteRange;
          assert.equal(offset,0);assert.equal(end+count,bytes.length);
          const raw=Buffer.from(bytes.toString('ascii',length+1,end-1),'hex');
          const {detachedPdfSignatureContents:envelope,derContents}=await engine('document/pdfSignatureAsn1');
          const cms=envelope(raw);
          assert.ok(cms && cms.length<raw.length && !derContents(raw));
          assert.equal(envelope(raw.subarray(0,cms.length-1)),undefined);
          assert.equal(envelope(Buffer.concat([raw,Buffer.alloc(65536)])),undefined);
          const content=join(out,'covered.bin');
          writeFileSync(content,Buffer.concat([bytes.subarray(0,length),bytes.subarray(end)]));
          execFileSync(process.env.MOKREW_TEST_OPENSSL??'openssl',['cms','-verify','-inform','DER','-binary','-noverify',
            '-content',content,'-out',join(out,'verified-content.bin')],{input:raw});
          assert.deepEqual(readFileSync(join(out,'verified-content.bin')),readFileSync(content));
          observation.independent='OpenSSL CMS binary verification, trust disabled';
          observation.negative={};
          for(const [reason,index] of [['signedComment',11],['nonzeroPadding',end-2]]) {
            const copy=Buffer.from(bytes);
            copy[index]^=1;
            const invalid=await signatures(parse(copy),{scope:'signatures'},{});
            observation.negative[reason]=invalid.items[0].integrity;
            assert.equal(invalid.items[0].rangeStatus,'covered');
            assert.equal(invalid.items[0].integrity,'invalid');
          }
        }
      });
      if(key==='forms'||key==='browser'||key.startsWith('invoice'))await task('annotation',()=>{
        const list=query('annotations',{page:1,limit:100}).items;
        observation.widgets=list.filter(i=>i.annotation.subtype==='Widget').length;
        observation.links=list.filter(i=>i.annotation.subtype==='Link').length;
        assert.equal(observation.widgets,e.widgets);
        assert.equal(observation.links,e.links);
        if(key==='forms') {
          const fields=query('fields',{limit:100}).items;
          observation.fields=fields.length;
          assert.ok(fields.length>=e.widgets);
        }
      });
    }
    assert.equal(sha(sample(name)),entry.sha256);
    save(key,observation);
    console.log(key,observation.pages,observation.revisions,observation.chars,observation.size,JSON.stringify(observation.errors));
    assert.deepEqual(observation.errors,{});
  });
}
