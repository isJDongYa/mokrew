import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas} from '@napi-rs/canvas';
import {engine,sample,sha,read,parse,out,save} from './pdf-core-runtime.mjs';
import {environmentBonds} from './pdf-core-raster.mjs';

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
const samples=JSON.parse(readFileSync(new URL('./pdf-core-public.json',import.meta.url)));
const reserved=samples.filter(s=>s.group==='holdout');
const report={repair:{},holdout:{},firstError:null};
const checkpoint=()=>save('endurance',report);
const record=(ast,bytes,started,cpu)=>({pages:ast.pages.length,objects:ast.model.objects.size,bytes:bytes.length,
  digest:sha(bytes),revisions:ast.model.xref.revisions.length,elapsedMs:performance.now()-started,cpu:process.cpuUsage(cpu),
  memory:process.memoryUsage(),rssPeakKiB:process.resourceUsage().maxRSS});
let position={};
const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
const verify=(path,k,n)=>JSON.parse(execFileSync(python,['-c',`import sys,json,pikepdf
file,k,n=sys.argv[1:]; n=int(n)
with pikepdf.open(file,attempt_recovery=False) as pdf:
    assert not pdf.check_pdf_syntax()
    if k=='images':
        p=pdf.pages[0]
        keys=[a[0] for a,op in pikepdf.parse_content_stream(p) if str(op)=='Do']
        new=p.Resources.XObject[str(keys[0])]
        assert new.Width==12 and new.Height==8 and new.SMask.Width==420
        assert new.read_bytes()[:3]==bytes([n,37,89])
        peer=pdf.pages[1].Resources.XObject.Excerpt
        assert peer.Width==420 and peer.objgen==p.Resources.XObject.MainScan.objgen and new.SMask.objgen==peer.SMask.objgen
    if k=='certified':
        notes=[str(a.Contents) for a in pdf.pages[0].Annots if a.Subtype=='/Ink']
        assert notes==['Inspection '+str(i+1) for i in range(n)]
    print(json.dumps(dict(pages=len(pdf.pages),objects=len(pdf.objects))))`,path,k,String(n)],{encoding:'utf8'}));

test('PDF-K-228 repeatedly edit and reopen four independent chains, then read held-out files without mutation',async()=>{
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
        const started=performance.now(),cpu=process.cpuUsage();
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
        chain.rounds.push({n,invalidated:change.affectedPages.length,independent,...record(ast,bytes,started,cpu)});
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
        const t=performance.now(),cpu=process.cpuUsage();
        const values=[];
        for(let p=1;p<=expected.pages;p++) {
          position.page=p;
          const result=read(ast,{scope:'text',page:p,order:'drawing',limit:100},{environmentBonds});
          values.push(result.items.map(i=>i.text));
        }
        const fingerprint=sha(JSON.stringify(values));
        first??=fingerprint;
        assert.equal(fingerprint,first);
        rounds.rounds.push({n,invalidated:0,fingerprint,...record(ast,bytes,t,cpu)});
      }
      assert.deepEqual(bytes,sample(name));checkpoint();
    }
    position={k:'book',phase:'continuous search',pass:0};
    const bytes=readFileSync(join(out,'book.pdf')),ast=parse(bytes);
    const t=performance.now();
    const scans=report.continuous=[];
    do {
      const n=++position.pass;
      const start=performance.now(),cpu=process.cpuUsage();
      const index=(n-1)%12+1;
      const query=read(ast,{scope:'search',query:'Parcel '+(7000+index)});
      assert.equal(query.visited.length,1000);
      assert.deepEqual(query.items.map(i=>i.page),[731+index]);
      scans.push({n,invalidated:0,...record(ast,bytes,start,cpu)});
    } while(performance.now()-t<60000);
    assert.ok(scans.length>=30);
    console.log('Measured PDF-K-228',JSON.stringify({files:Object.keys(report.repair).length,rounds:48,
      holdout:reserved.length,passes:scans.length,ms:performance.now()-t}));
  }catch(error){report.firstError={...position,message:error.message.slice(0,250)};throw error}
  finally{
    checkpoint();
    const sequence=list=>({count:list.length,peakRssKiB:Math.max(0,...list.map(r=>r.rssPeakKiB)),
      peakBytes:Math.max(0,...list.map(r=>r.bytes)),elapsedMs:list.reduce((m,r)=>m+r.elapsedMs,0)});
    save('endurance-summary',{firstError:report.firstError,
      repair:report.repair,holdout:report.holdout,continuous:sequence(report.continuous??[]),
      detailSha256:sha(readFileSync(join(out,'endurance.json')))});
  }
});
