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
import { environmentBonds, canvas as surfaceKit } from './support/raster.mjs';
import { engine, sample, sha, read, parse, out, save, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
const { createCanvas } = surfaceKit;

const {createPdf2DocumentSession:open,openPdf2CertifiedAnnotationSession:certified}=await engine('editing/pdfDocumentSession');
const {inspectPdfSignatures:inspect}=await engine('document/pdfSignatureInspection');
const primary={
  book:'pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf',
  images:'pdf-29-shared-image-and-soft-mask.pdf',
  pages:'pdf-07-long-document-search.pdf',
  certified:'arlington-certified-annotations/pdf20-certified-release-inspection.pdf',
};
const trust={trustAnchors:[sample('arlington-certified-annotations/fixture-signing-root.pem').toString('utf8')]};
const text=(a,page)=>read(a,{scope:'text',page}).items;
const picture=a=>read(a,{scope:'objects',page:1,limit:100}).items.find(i=>i.type==='image').item;
const titles=a=>a.pages.map((_,i)=>text(a,i+1)[1].text);
const readers={certified:async(name,b)=>certified(name,b,trust)};
const samples=JSON.parse(readFileSync(new URL('./support/public.json',import.meta.url)));
const reserved=samples.filter(s=>s.group==='holdout');
const report={repair:{},holdout:{},firstError:null};
const checkpoint=()=>save('repeated-edits',report);
const record=(ast,bytes)=>({pages:ast.pages.length,objects:ast.model.objects.size,bytes:bytes.length,
  digest:sha(bytes),revisions:ast.model.xref.revisions.length});
let position={};
const script=fileURLToPath(new URL('./support/repeated-edits.py',import.meta.url));
const verify=(path,k,n)=>JSON.parse(execFileSync(verifier,[script,path,k,String(n)],{encoding:'utf8',timeout:90000}));

test('Repeatedly edit and reopen four independent chains, then read held-out files without mutation',async()=>{
  try{
    assert.equal(reserved.length,4);
    const named=new Set();
    for(const [k,name] of Object.entries(primary)) {
      position={k,phase:'setup'};
      const initial=sample(name);
      const dest=join(out,k+'.pdf');
      writeFileSync(dest,initial);
      const load=readers[k]??open;
      const chain=report.repair[k]={name,source:sha(initial),rounds:[]};
      named.add(chain.source);
      const expected=new Map();
      for(let n=1;n<=12;n++){
        position={k,n,phase:'open'};
        const before=readFileSync(dest);
        const session=await load(name,before);
        const a=session.ast();
        let command,check;
        if(k==='book'){
          const page=731+n;
          const value='Parcel '+String(7000+n);
          for(const [idx,prior] of expected)assert.equal(text(a,idx)[0].text,prior);
          command={operation:'replaceText',pageNumber:page,target:text(a,page)[0].editTarget,text:value};
          expected.set(page,value);
          check=ast=>{
            assert.equal(ast.pages.length,1000);
            for(const [idx,title] of expected)assert.equal(text(ast,idx)[0].text,title);
            const query=read(ast,{scope:'search',query:value});
            assert.equal(query.visited.length,1000);
            assert.deepEqual(query.items.map(i=>i.page),[page]);
          };
        } else if(k==='images'){
          const image=picture(a),canvas=createCanvas(12,8),ctx=canvas.getContext('2d');
          ctx.fillStyle='rgb('+n+',37,89)';ctx.fillRect(0,0,12,8);
          command={operation:'replaceImageOccurrence',pageNumber:1,imageName:image.name,target:image.editTarget,
            mimeType:'image/png',fit:'preserve',dataBase64:canvas.toBuffer('image/png').toString('base64')};
          check=ast=>{
            const updated=picture(ast);
            assert.deepEqual([updated.width,updated.height,updated.transform,updated.softMask],[12,8,image.transform,image.softMask]);
          };
        } else if(k==='pages'){
          const order=titles(a);
          const position=(n*7)%47+2;
          order.splice(position-1,0,order.shift());
          command={operation:'movePage',pageNumber:1,position};
          check=ast=>assert.deepEqual(titles(ast),order);
        } else {
          assert.ok(session.certifiedAnnotationsOnly);
          command={operation:'addInkAnnotation',pageNumber:1,inkList:[[308,121+n,329,159+n,347,144+n,386,198+n,431,149+n]],
            width:2,color:[.86,.095,.16],text:'Inspection '+n};
          check=async ast=>{
            const info=await inspect(ast.model,{...trust,includeValidationEvidence:false});
            const signature=info.entries.find(i=>i.permission===3);
            assert.deepEqual([signature.integrity,signature.trust,signature.changeScope.status,signature.laterRevisions],
              ['valid','trusted','permitted-annotations',n]);
            const items=read(ast,{scope:'annotations',page:1,limit:100}).items;
            assert.equal(items.filter(i=>i.annotation.contents?.startsWith('Inspection ')).length,n);
          };
        }
        position.phase='apply';
        const change=session.apply(command);
        assert.ok(change.changed && change.affectedPages.length>0);
        const changed=session.ast();
        session.undo(); assert.equal(session.ast(),a);
        session.redo(); assert.equal(session.ast(),changed);
        position.phase='save';
        const encoded=Buffer.from(session.save());
        if(k==='certified')assert.ok(encoded.subarray(0,before.length).equals(before));
        writeFileSync(dest,encoded);session.close();
        position.phase='reopen';
        const bytes=readFileSync(dest);
        const after=await load(name,bytes);
        const ast=after.ast();
        await check(ast);
        position.phase='independent';
        const independent=verify(dest,k,n);
        assert.equal(independent.pages,ast.pages.length);
        chain.rounds.push({n,invalidated:change.affectedPages.length,independent,...record(ast,bytes)});
        after.close();checkpoint();
      }
      assert.deepEqual(initial,sample(name));
    }
    for(const {name,key,sha256,expected} of reserved){
      position={k:key,phase:'holdout'};
      assert.ok(!named.has(sha256));
      const bytes=sample(name);
      assert.equal(sha(bytes),sha256);
      const ast=parse(bytes);
      const rounds=report.holdout[key]={name,source:sha256,rounds:[]};
      assert.equal(ast.pages.length,expected.pages);
      let first;
      for(let n=1;n<=12;n++){
        position.n=n;
        const values=[];
        for(let p=1;p<=expected.pages;p++) {
          position.page=p;
          const result=read(ast,{scope:'text',page:p,order:'drawing',limit:100},{environmentBonds});
          values.push(result.items.map(i=>i.text));
        }
        const fingerprint=sha(JSON.stringify(values));
        first??=fingerprint;
        assert.equal(fingerprint,first);
        rounds.rounds.push({n,invalidated:0,fingerprint,...record(ast,bytes)});
      }
      assert.deepEqual(bytes,sample(name));checkpoint();
    }
    position={k:'book',phase:'continuous search',pass:0};
    const bytes=readFileSync(join(out,'book.pdf')),ast=parse(bytes);
    const scans=report.continuous=[];
    // Re-read each of the twelve edited pages in three complete search cycles.
    for(let n=1;n<=36;n++){
      position.pass=n;
      const index=(n-1)%12+1;
      const query=read(ast,{scope:'search',query:'Parcel '+(7000+index)});
      assert.equal(query.visited.length,1000);
      assert.deepEqual(query.items.map(i=>i.page),[731+index]);
      scans.push({n,invalidated:0,...record(ast,bytes)});
    }
  }catch(error){report.firstError={...position,message:error.message.slice(0,250)};throw error}
  finally{checkpoint()}
});
