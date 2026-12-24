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
import { installed } from '../document-check.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {inflateSync} from 'node:zlib';
import {canvas as installedCanvas,raster} from './support/raster.mjs';
const {createCanvas,loadImage}=installedCanvas;
import { compile, engine, fixtures, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';

const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
const file='pdf-42-native-image-filters-and-stencils.pdf',shared='pdf-29-shared-image-and-soft-mask.pdf';
const images=ast=>read(ast,{scope:'objects',page:1,limit:100}).items.filter(i=>i.type==='image').map(i=>i.item);
test('PDF-K-133 retain native soft and hard masks and resolve color keys before replacing source colors',()=>{
  const report=[];
  for(const [name,kind] of [['Soft','RGB'],['Soft','RGBA'],['Explicit','JPEG'],['Explicit','RGBA'],['Key','RGB'],['Key','RGBA'],['MainScan','RGB']]){
    const source=name==='MainScan'?shared:file;
    const original=sample(source),s=open(source,original),a=s.ast();
    const all=images(a),index=all.findIndex(r=>r.name===name),target=all[index];
    const png=execFileSync(verifier,['-c',`from PIL import Image
import sys
kind=sys.argv[1]
im=Image.new("RGBA" if kind=="RGBA" else "RGB",(4,8),(0,0,255,128) if kind=="RGBA" else (0,0,255))
im.save(sys.stdout.buffer,format="JPEG" if kind=="JPEG" else "PNG")`,kind]);
    const command={operation:'replaceImageOccurrence',pageNumber:1,imageName:target.name,target:target.editTarget,
      mimeType:kind==='JPEG'?'image/jpeg':'image/png',fit:'preserve',dataBase64:png.toString('base64')};
    const preview=stage(a,command);
    assert.equal(s.ast(),a);
    const id=name+'-'+kind;
    const predicted=join(out,id+'-preview.pdf'),saved=join(out,id+'.pdf');
    writeFileSync(predicted,compile(preview));
    s.apply(command);
    const b=s.ast();
    assert.deepEqual(images(b).map(i=>i.transform),all.map(i=>i.transform));
    s.undo();assert.equal(s.ast(),a);
    s.redo();assert.equal(s.ast(),b);
    writeFileSync(saved,compile(b));
    s.close();
    const after=images(parse(readFileSync(saved)));
    assert.deepEqual(after.map(i=>i.transform),all.map(i=>i.transform));
    assert.equal(after[index].width,4);
    assert.equal(after[index].height,8);
    const verify=JSON.parse(execFileSync(verifier,['-c',`import json,sys,pikepdf,pymupdf
path,preview,saved,name,kind,alias=sys.argv[1:]
with pikepdf.open(path) as s,pikepdf.open(saved,attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 old=s.pages[0].Resources.XObject['/'+name]
 new=d.pages[0].Resources.XObject['/'+alias]
 if name!='Key' and kind!='RGBA':
  key='/Mask' if name=='Explicit' else '/SMask'
  assert old[key].objgen==new[key].objgen and old[key].read_bytes()==new[key].read_bytes()
  alpha=list(new[key].read_bytes()[:12])
 else:
  alpha=list(new.SMask.read_bytes())
  assert len(alpha)==32
  base=[[0,128],[255,0]] if name=='Soft' else [[0,255],[255,0]] if name=='Key' else [[255,0,0,255],[0,255,0,0]]
  factor=128 if kind=='RGBA' else 255
  expected=[round(base[y//4][x*len(base[0])//4]*factor/255) for y in range(8) for x in range(4)]
  assert alpha==expected,(alpha,expected)
with pymupdf.open(path) as a,pymupdf.open(preview) as b,pymupdf.open(saved) as c:
 pix=lambda p:p.get_pixmap(alpha=False).samples
 assert len(a)==len(b)==len(c)
 assert all(pix(x)==pix(y) for x,y in zip(b,c))
 changes=[i+1 for i in range(len(c)) if pix(a[i])!=pix(c[i])]
 assert changes==[1],changes
print(json.dumps(dict(changed=changes,mask=alpha)))`,join(fixtures,source),predicted,saved,name,kind,after[index].name],{encoding:'utf8'}));
    report.push({source,original:sha(original),id,alias:after[index].name,verify,after:sha(readFileSync(saved))});
    save('masks',report);
  }
});

test('PDF-S03-011 an affine image and its soft mask sample the same texels',async()=>{
  const {applyPdfDocumentAstMutation}=await engine('document/pdfDocumentAst');
  const { pdfDict } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
  const original=sample(shared),source=parse(original);
  const page=source.model.getPageTree().pages[0],ref=page.dict.entries.Contents.at(-1);
  const matrix=[300,150,-90,210,165,235];
  const body='q 0.8 0.6 0.4 rg 0 0 612 792 re f '+matrix.join(' ')+' cm /MainScan Do Q\n';
  const value={kind:'stream',dict:pdfDict({}),data:Buffer.from(body,'latin1')};
  const ast=applyPdfDocumentAstMutation(source,{objects:[{ref,value}]});
  const bytes=compile(ast),file=join(out,'affine-smask.pdf');
  writeFileSync(file,bytes);
  const reopened=parse(readFileSync(file));
  assert.deepEqual(images(reopened)[0].transform,matrix);
  const samples=doc=>{
    const {model}=doc,p=model.getPageTree().pages[0];
    const main=model.resolve(model.resolve(p.resources.entries.XObject).entries.MainScan);
    const mask=model.resolve(main.dict.entries.SMask);
    return [inflateSync(main.data),inflateSync(mask.data)];
  };
  const [colors,gray]=samples(source);
  assert.deepEqual(samples(reopened),[colors,gray]);
  assert.equal(sha(await raster(file,ast,1,1)),sha(await raster(file,reopened,1,1)));
  const report={shared,original:sha(original),pdf:sha(bytes),matrix,colors:sha(colors),alpha:sha(gray),planes:[]};
  for(const scale of [3,6])for(const backend of ['native','poppler']){
    const png=backend==='native'?await raster(file,reopened,1,scale):
      execFileSync('pdftoppm',['-png','-r',String(scale*72),'-singlefile',file],{maxBuffer:16*1024*1024});
    writeFileSync(join(out,'affine-'+backend+'-'+scale+'.png'),png);
    const image=await loadImage(png);
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    const [a,b,c,d,e,f]=matrix;
    const plane={backend,scale,digest:sha(png),areas:[]};
    for(const [x0,y0,x1,y1,opacity] of [[45,87,150,133,0],[173,97,203,136,112]]){
      const area={opacity,counts:{},exceptions:[],maxError:0};
      for(let y=y0-2;y<y1+2;y++)for(let x=x0-2;x<x1+2;x++){
        const index=y*420+x,u=(x+.5)/420,v=1-(y+.5)/168;
        const px=Math.floor((a*u+c*v+e)*scale),py=Math.floor((b*u+d*v+f)*scale);
        const actual=[...ctx.getImageData(px,image.height-1-py,1,1).data];
        assert.equal(actual.pop(),255);
        const alpha=gray[index];
        const inside=x>=x0 && x<x1 && y>=y0 && y<y1;
        assert.equal(alpha,inside?opacity:255);
        area.counts[alpha]=(area.counts[alpha]??0)+1;
        const expected=[204,153,102].map((bg,i)=>Math.round((colors[3*index+i]*alpha+bg*(255-alpha))/255));
        const delta=Math.max(...expected.map((n,i)=>Math.abs(n-actual[i])));
        area.maxError=Math.max(area.maxError,delta);
        if(delta>1)area.exceptions.push({x,y,px,py,actual,expected});
      }
      plane.areas.push(area);
    }
    report.planes.push(plane);
    save('affine-smask',report);
    if(backend==='native' || scale===6)assert.ok(plane.areas.every(area=>area.maxError<=1));
  }
});
