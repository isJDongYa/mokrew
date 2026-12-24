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
import { engine, fixtures, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import subprocess,{execFileSync} from 'node:child_process';
import { syncBuiltinESMExports } from 'node:module';
import { environmentBonds, raster } from './support/raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const documents=[
  "pdf-68-passive-media-and-print-annotations.pdf",
  "pdf-70-embedded-audio-and-video.pdf",
  "arlington-classic-3d/pdf20-classic-u3d-embedded.pdf",
  "arlington-alternate-image-selection/pdf20-alternate-image-selection.pdf",
  "arlington-authored-model-details/pdf20-model-sections-measurements-and-geo.pdf",
  "arlington-rich-media-views/pdf17-adobe3-reservoir-console.pdf"
];
const view=(a,scope)=>read(a,{scope,page:1,limit:100},{environmentBonds}).items;
const verify=String.raw`import sys,pikepdf as p,json,hashlib
from PIL import Image,ImageChops
def fingerprint(x):
    if isinstance(x,p.Stream):
        return x.stream_dict.unparse()+x.read_raw_bytes()
    return x.unparse(resolved=True) if isinstance(x,p.Object) else str(x).encode()
digest=lambda b:hashlib.sha256(b).hexdigest()
source,before,after,imageA,imageB=sys.argv[1:]
with p.open(source) as src,p.open(before) as a,p.open(after,attempt_recovery=False) as b:
    assert len(src.pages)==len(a.pages)==len(b.pages)
    assert b.check_pdf_syntax()==a.check_pdf_syntax()
    contents=a.pages[0].Contents
    allowed={x.objgen for x in (contents if isinstance(contents,p.Array) else [contents])}
    targets={}
    for obj in a.objects:
        if not isinstance(obj,p.Object) or obj.objgen in allowed:continue
        peer=b.get_object(obj.objgen)
        assert fingerprint(obj)==fingerprint(peer),obj.objgen
        if isinstance(obj,p.Stream) or (isinstance(obj,p.Dictionary) and obj.get('/Subtype') is not None):
            targets[str(obj.objgen)]=digest(fingerprint(obj))
    for obj in src.objects:
        if isinstance(obj,p.Stream) and obj.objgen not in allowed:
            assert fingerprint(obj)==fingerprint(b.get_object(obj.objgen)),obj.objgen
    def annotation(doc):
        return [(str(x.Subtype),str(x.objgen),digest(fingerprint(x.AP.N)) if '/AP' in x and '/N' in x.AP else None)
                for x in doc.pages[0].get('/Annots',[])]
    assert annotation(src)==annotation(a)==annotation(b)
    def picture(path):
        im=Image.open(path).convert('RGBA')
        base=Image.new('RGB',im.size,'white')
        base.paste(im,mask=im.getchannel('A'))
        return base
    left,right=picture(imageA),picture(imageB)
    diff=ImageChops.difference(left,right).getbbox()
    assert diff and diff[3]-diff[1]<35 and diff[2]-diff[0]<65,diff
    print(json.dumps(dict(objects=len(a.objects),protected=targets,annotations=annotation(b),delta=diff,pages=len(b.pages))))`;
test('PDF-K-140 keep authored posters and alternate graphics when native text on the same page changes',async()=>{
  const report=[];
  for(const [i,name] of documents.entries()){
    const source=sample(name);
    const prefix=join(out,'media-'+i);
    const before=prefix+'-before.pdf',after=prefix+'-after.pdf';
    let base=source;
    const launchers=['exec','execSync','spawn','spawnSync','execFile','execFileSync','fork'];
    const originals=Object.fromEntries(launchers.map(key=>[key,subprocess[key]]));
    const launches=[];
    let record;
    try{
      for(const key of launchers)subprocess[key]=()=>{launches.push(key);throw new Error('Unexpected process during passive PDF read')};
      syncBuiltinESMExports();
      if(i===0||i===3){
        const s=open(name,source,{environmentBonds});
        const before=view(s.ast(),'text');
        if(!i)assert.ok(before.length&&before.every(r=>r.reason==='shared-stream'&&!r.editTarget));
        else assert.equal(before.length,0);
        const a=s.ast();
        s.apply({operation:'appendText',pageNumber:1,x:7,y:7,fontSize:6,text:'Image area'});
        s.undo();assert.equal(a,s.ast());s.redo();
        base=Buffer.from(s.save());s.close();
      }
      writeFileSync(before,base);
      const doc=open(name,readFileSync(before),{environmentBonds});
      const a=doc.ast();
      const features=view(a,'capabilities');
      assert.ok(features.every(r=>r.edit==='unsupported'&&r.reason));
      const row=view(a,'text').find(item=>item.editTarget);
      assert.ok(row,name);
      const text=row.text.slice(0,-1)+'X';
      const change=doc.apply({operation:'replaceText',pageNumber:1,target:row.editTarget,text});
      assert.ok(change.changed);
      doc.undo();assert.equal(doc.ast(),a);
      doc.redo();assert.ok(view(doc.ast(),'text').some(r=>r.text===text));
      writeFileSync(after,Buffer.from(doc.save()));doc.close();
      const encoded=readFileSync(after);
      assert.ok(encoded.subarray(0,base.length).equals(base));
      const b=parse(encoded,{environmentBonds});
      assert.ok(view(b,'text').some(r=>r.text===text));
      assert.deepEqual(view(b,'capabilities'),features);
      for(const [ast,suffix] of [[a,'before'],[b,'after']])
        writeFileSync(prefix+'-'+suffix+'.png',await raster(name,ast,1,1));
      for(let p=2;p<=a.pages.length;p++)assert.equal(sha(await raster(name,a,p,1)),sha(await raster(name,b,p,1)));
      assert.deepEqual(launches,[]);
      record={name,source:sha(source),base:sha(base),modified:sha(encoded),launches,
        features:features.map(r=>[r.nodeId,r.feature,r.display,r.reason]),original:row.text,text};
    }finally{
      Object.assign(subprocess,originals);syncBuiltinESMExports();
    }
    const inspection=JSON.parse(execFileSync(verifier,['-c',verify,
      join(fixtures,name),before,after,prefix+'-before.png',prefix+'-after.png'],{encoding:'utf8'}));
    report.push({...record,inspection});
    save('media',report);
    assert.deepEqual(sample(name),source);
  }
});
