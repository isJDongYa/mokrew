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
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {deflateSync} from 'node:zlib';
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {verifier, sample, engine, sha, out, save, parse, compile} from './support/runtime.mjs';

const {applyPdfDocumentAstMutation:apply,readPdfAstContentStream:content}=await engine('document/pdfDocumentAst');
const {replacePdfContentStreamAstNodes:replace}=await engine('document/pdfDocumentContentAst');
const {decodePdfStreamDataWithDiagnostics:inspect,decodePdfStreamData:decode}=await engine('filters/pdfFilters');
const {createPdfIncrementalUpdate:forge}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const ref=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data,'latin1')});
const strict=(data,opts={})=>{
  const a=parse(data,{repairPageTree:false,strictPageTree:true,strictSyntax:true,strictFields:true,...opts});
  assert.deepEqual(a.source.crossReferenceRepairs,[]);
  assert.deepEqual(a.pageTreeRepairs,[]);
  return a;
};
const persist=(label,bytes)=>{
  const file=join(out,label+'.pdf');
  writeFileSync(file,bytes);
  return readFileSync(file);
};
const file='pdf-37-hybrid-reference-and-filter-pipeline.pdf';
const seed=sample(file);
const base=strict(seed);
const obj=(a,id)=>a.model.resolve(ref(id));
const make=(raw,filter,params)=>{
  const Filter=Array.isArray(filter) ? filter.map(name) : name(filter);
  return stream(raw,{Filter,...(params===undefined ? {} : {DecodeParms:params})});
};
function check(label,value,expected,invalid=[],codes=[]) {
  const root=base.model.trailer.entries.Root;
  const material=apply(base,{objects:[{ref:root,value:dict({...base.model.catalog.entries,XXDecode:ref(27)})},{ref:ref(27),value}]});
  const data=persist(label+'-source',compile(material)),a=strict(data);
  const read=a=>{
    const s=a.model.resolve(a.model.catalog.entries.XXDecode);
    const result=inspect(s.data,s.dict,{strict:true});
    assert.deepEqual(result.unsupportedFilters,[]);
    assert.equal(result.diagnostics,undefined);
    assert.deepEqual(result.data,expected);
    assert.equal(sha(s.data),sha(value.data));
    return {source:a.objectNodes.get('27 0').source,raw:sha(s.data),bytes:s.data.length,
      filters:result.appliedFilters,decodedLength:result.data.length,decoded:sha(result.data)};
  };
  const before=read(a);
  const current=obj(a,27);
  const edit=apply(a,{objects:[{ref:ref(27),value:{...current,dict:dict({...current.dict.entries,XXTest:true})}}]});
  assert.equal(obj(a,27).dict.entries.XXTest,undefined);
  const output=persist(label+'-saved',compile(edit)),reopened=strict(output),after=read(reopened);
  assert.ok(output.subarray(0,data.length).equals(data));
  assert.equal(obj(reopened,27).dict.entries.XXTest,true);
  const failures=[];
  for(const [i,[damage,pattern]] of invalid.entries()) {
    const bytes=persist(label+'-invalid-'+i,forge(a.model,{objects:[{ref:ref(27),value:damage}]}));
    const parsed=strict(bytes);
    const bad=obj(parsed,27);
    let tolerant;
    try {tolerant=inspect(bad.data,bad.dict).diagnostics}
    catch(e){tolerant={message:e.message,code:e.code}}
    assert.ok(tolerant,'silently accepted damaged stream '+i);
    assert.throws(()=>inspect(bad.data,bad.dict,{strict:true}),error=>{
      assert.match(error.message,pattern);
      failures.push({sha256:sha(bytes),strict:error.message,tolerant,source:parsed.objectNodes.get('27 0').source});
      return true;
    });
  }
  const result={file,label,version:a.source.effectiveVersion,input:sha(data),saved:sha(output),revision:edit.revision,
    before,after,failures,codes};
  save(label,result);
  return result;
}
test('S08-001 ASCIIHex accepts the six whitespace bytes and pads only the low nibble',()=>{
  const f='ASCIIHexDecode';
  check('S08-001',make(' 0\t1\0A\nb\rC\f>ignored',f),Buffer.from([1,171,192]),[
    [make('01G>',f),/Invalid hexadecimal/u],[make('01ABC',f),/missing-eod/u]]);
});
test('S08-002 ASCII85 zero, short groups, and end markers',()=>{
  const f='ASCII85Decode';
  const cases=['z!!~>','z!!!~>','z!!!!~>','z!!!!!~>'].map((raw,index)=>check('S08-002-'+index,make(raw,f),Buffer.alloc(index+5),[
    [make('!z!!~>',f),/Invalid digit/u],[make('z!~>',f),/at least two/u],[make('z!!',f),/missing-eod/u]]));
  save('S08-002',{file,cases});
});
test('S08-003 stored deflate blocks cross 65535-byte boundaries without resetting the checksum',()=>{
  const expected=Buffer.alloc(196703);
  for(let i=0;i<expected.length;i++)expected[i]=(i*29+(i>>>12))%251;
  const bytes=deflateSync(expected,{level:0}),checksum=Buffer.from(bytes);
  checksum[checksum.length-1]^=1;
  const f='FlateDecode';
  check('S08-003',make(bytes,f),expected,[[make(checksum,f),/incorrect data check/u],
    [make(bytes.subarray(0,-9),f),/unexpected end/u],[make(Buffer.concat([bytes,Buffer.from([1])]),f),/trailing bytes/u]]);
});
function literalLzw(early) {
  // Literal codes only. Each emitted byte has an independently known
  // expansion, including immediately before and after the clear code.
  const positions=[],pieces=[],out=[];
  const put=(code,width)=>pieces.push(code.toString(2).padStart(width,'0'));
  put(256,9);
  for (let block=0;block<2;block++) {
    let prior=9;
    for(let j=0;j<3950;j++) {
      const width=j<255-early?9:j<767-early?10:j<1791-early?11:12;
      if(width!==prior)positions.push({block,j,width});
      prior=width;
      const literal=(j*19+block*13)%256;
      put(literal,width);
      out.push(literal);
    }
    put(block?257:256,12);
  }
  const text=pieces.join('');
  const bits=text.padEnd(Math.ceil(text.length/8)*8,'0');
  return {data:Buffer.from(bits.match(/.{8}/gu).map(x=>parseInt(x,2))),expected:Buffer.from(out),positions};
}
test('S08-004 LZW EarlyChange differs at each width transition, including after a reset',()=>{
  const cases=[0,1].map(early=>{
    const f='LZWDecode',value=literalLzw(early);
    const filter=n=>make(value.data,f,dict({EarlyChange:n}));
    return check('S08-004-'+early,filter(early),value.expected,[
      [filter(2),/early-change/u],[make(value.data.subarray(0,-2),f,dict({EarlyChange:early})),/before end-of-data/u],
      [filter(1-early),/dictionary code|before end-of-data/u]],value.positions);
  });
  assert.notEqual(cases[0].before.raw,cases[1].before.raw);
  assert.equal(cases[0].before.decoded,cases[1].before.decoded);
  save('S08-004',{file,cases});
});
test('S08-005 literal, repeated and end-of-data packets cannot consume each other',()=>{
  const f='RunLengthDecode';
  check('S08-005',make([1,65,66,253,67,0,128,255,68,128,0,3],f),Buffer.from([65,66,67,67,67,67,128,68,68]),[
    [make([1,65],f),/literal run/u],[make([255],f),/repeat run/u],[make([0,128],f),/missing-eod/u]]);
});
test('S08-011 TIFF channel differencing resets on each row, including packed samples',()=>{
  const f='FlateDecode',cases=[];
  for(const [bits,rows,expected] of [
    [4,'123111 e10f2f','123234 e10d3f'],
    [16,'11220020ffff0001ffff0001 ffff12341111000200000003','11220020ffff1123001f0000 ffff12341111000112341114']
  ]) {
    const p=dict({Predictor:2,Colors:3,Columns:2,BitsPerComponent:bits});
    const data=Buffer.from(rows.replace(' ',''),'hex');
    cases.push(check('S08-011-'+bits,make(deflateSync(data),f,p),Buffer.from(expected.replace(' ',''),'hex'),
      [[make(deflateSync(data.subarray(0,-1)),f,p),/Invalid PDF TIFF predictor layout/u]]));
  }
  save('S08-011',{file,cases});
});
test('S08-012 PNG up, sub, average and Paeth each use the entire preceding row',()=>{
  const rows=Buffer.from([0,10,20,30,40,1,1,2,3,4,2,1,2,3,4,3,0,0,0,0,4,0,0,0,0]);
  const expected=Buffer.from([10,20,30,40,1,3,6,10,2,5,9,14,1,3,6,10,1,3,6,10]);
  const p=dict({Predictor:15,Colors:1,Columns:4,BitsPerComponent:8});
  const f='FlateDecode';
  const wrong=Buffer.from(rows);wrong[15]=5;
  check('S08-012',make(deflateSync(rows),f,p),expected,[[make(deflateSync(wrong),f,p),/predictor|filter/iu]]);
});
test('S08-013 null placeholder keeps the subsequent decoder parameter in its slot',()=>{
  const f=['ASCIIHexDecode','FlateDecode'];
  const p=dict({Predictor:12,Colors:1,Columns:3,BitsPerComponent:8});
  const data=deflateSync(Buffer.from([2,1,2,3,2,3,2,1])).toString('hex')+'>';
  check('S08-013',make(data,f,[null,p]),Buffer.from([1,2,3,4,4,4]),[
    [stream(data,{Filter:[name(f[0]),null,name(f[1])],DecodeParms:[null,null,p]}),/Invalid PDF filter at index 1/u]]);
});
function editWord(a,number,word) {
  const refId=ref(number);
  const current=content(a,refId);
  const index=current.nodes.findIndex(n=>n.operator==='Tj');
  assert.ok(index>=0);
  const next=current.nodes.map((n,i)=>i===index ? {...n,operands:[word]} : n);
  return apply(a,{contentStreams:[{ref:refId,ast:replace(current,next)}]});
}
test('S08-014 an unsupported filter remains opaque while editing another page',()=>{
  const file='pdf-09-page-organization.pdf',source=sample(file);
  const initial=strict(source),last=obj(initial,16).entries;
  const resource=dict({...last.Resources.entries,XObject:dict({XXOpaque:ref(23)})});
  const unknown=stream('42 00 FF 7F 19>',{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,18,18],
    Filter:[name('ASCIIHexDecode'),name('XXNoCodec')],DecodeParms:[null,null],Resources:dict({})});
  const draft=apply(initial,{objects:[{ref:ref(16),value:dict({...last,Resources:resource})},{ref:ref(23),value:unknown}]});
  const bytes=persist('S08-014-source',compile(draft)),before=strict(bytes);
  const edit=editWord(before,4,'Edited first page');
  const saved=persist('S08-014-saved',compile(edit)),after=strict(saved);
  assert.ok(saved.subarray(0,bytes.length).equals(bytes));
  assert.equal(content(before,ref(4)).nodes.find(n=>n.operator==='Tj').operands[0],'Foreword');
  assert.equal(content(after,ref(4)).nodes.find(n=>n.operator==='Tj').operands[0],'Edited first page');
  const read=a=>{
    const caller=obj(a,16).entries.Resources.entries.XObject.entries.XXOpaque;
    assert.deepEqual(caller,ref(23));
    const s=a.model.resolve(caller);
    const report=inspect(s.data,s.dict);
    assert.deepEqual(report.appliedFilters,['ASCIIHexDecode']);
    assert.deepEqual(report.unsupportedFilters,['XXNoCodec']);
    assert.throws(()=>decode(s.data,s.dict),/Unsupported PDF stream filters: XXNoCodec/u);
    return {caller,filters:s.dict.entries.Filter,data:sha(s.data),span:a.objectNodes.get('23 0').source.objectSpan};
  };
  assert.deepEqual(read(before),read(after));
  save('S08-014',{file,version:after.source.effectiveVersion,revision:edit.revision,
    input:sha(bytes),saved:sha(saved),before:read(before),after:read(after)});
});

test('S08-010 explicit Crypt is consumed once under the fixture editing grant',async()=>{
  const {loadProtectedPdfForReading:unlock}=await engine('document/pdfDocumentAccess');
  const {createPdfDocumentAst:fromModel}=await engine('document/pdfDocumentAst');
  const {createPdfProtectedIncrementalUpdate:authorize}=await engine('document/pdfProtectedIncrementalUpdate');
  const file='comparison-34-r6-explicit-crypt-filters.pdf';
  const access='synthetic-owner-34';
  const original=sample(file);
  const read=bytes=>{
    const locked=strict(bytes);
    assert.notEqual(locked.model.security.decryption.status,'authenticated');
    const s=obj(locked,11);
    assert.deepEqual(s.dict.entries.Filter.map(n=>n.value),['Crypt','FlateDecode']);
    assert.equal(s.dict.entries.DecodeParms[0].entries.Name.value,'StdCF');
    assert.deepEqual(inspect(s.data,s.dict).unsupportedFilters,['Crypt']);
    assert.throws(()=>decode(s.data,s.dict),/Unsupported PDF stream filters: Crypt/u);
    const current=fromModel(unlock(bytes,access),{repairPageTree:false});
    assert.equal(current.model.security.decryption.status,'authenticated');
    const plain=obj(current,11);
    assert.deepEqual(plain.dict.entries.Filter.map(n=>n.value),['FlateDecode']);
    const clear=inspect(plain.data,plain.dict,{strict:true});
    assert.deepEqual(clear.appliedFilters,['FlateDecode']);
    assert.match(clear.data.toString('latin1'),/AESV3 EXPLICIT STDCF 34/u);
    assert.ok(content(current,ref(11)).nodes.some(n=>n.operator==='Tj'));
    return {locked,current,record:{filterOrder:['Crypt','FlateDecode'],span:locked.objectNodes.get('11 0').source.objectSpan,
      encrypted:sha(s.data),compressed:sha(plain.data),decoded:sha(clear.data)}};
  };
  const before=read(original);
  const grant=authorize(before.locked.model,before.current.model,access);
  const edited=editWord(before.current,4,'EDITED');
  assert.throws(()=>compile(edited));
  const saved=persist('S08-010-saved',compile(edited,{protection:grant}));
  assert.ok(saved.subarray(0,original.length).equals(original));
  const after=read(saved);
  assert.deepEqual(after.record,before.record);
  assert.equal(content(after.current,ref(4)).nodes.find(n=>n.operator==='Tj').operands[0],'EDITED');
  save('S08-010',{file,input:sha(original),saved:sha(saved),revision:edited.revision,
    version:after.current.source.effectiveVersion,before:before.record,after:after.record});
});
import {canvas} from './support/raster.mjs';
const { createCanvas,loadImage } = canvas;
import * as crypto from 'node:crypto';
import * as files from 'node:fs';
import * as modules from 'node:module';
const {createPdfPreviewDocumentSourceFromAst:preview}=await engine('pdfEngine');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.cryptography':crypto,
  'mokrew.trait.environment.filesystem':files,
  'mokrew.trait.environment.module':modules,
})[id]};
const python=verifier;
const pythonBytes=(source,...args)=>execFileSync(python,['-c',source,...args]);
async function images(a,label) {
  const src=preview(label+'.pdf',a,{environmentBonds});
  const doc=await src.createPreviewSnapshot(path=>path);
  const result=[];
  for(const page of doc.pages)for(const image of page.images) {
    const resource=await src.readImageResourceBuffer(image.resourceId);
    const {buffer}=resource;
    writeFileSync(join(out,label+'-p'+page.pageNumber+'-'+image.name+'.png'),buffer);
    const bitmap=await loadImage(buffer);
    const canvas=createCanvas(bitmap.width,bitmap.height),ctx=canvas.getContext('2d');
    ctx.drawImage(bitmap,0,0);
    const pixels=Buffer.from(ctx.getImageData(0,0,canvas.width,canvas.height).data);
    const pixel=(x,y)=>[...pixels.subarray((y*canvas.width+x)*4,(y*canvas.width+x+1)*4)];
    result.push({name:image.name,page:page.pageNumber,resourceId:image.resourceId,sha256:sha(pixels),
      colors:image.colorSpace,width:bitmap.width,height:bitmap.height,pixel,pixels});
  }
  return result;
}
function imageRecord({pixels,pixel,...rest}) {return rest}
function keep(a,objectNumber) {
  const value=obj(a,objectNumber);
  return apply(a,{objects:[{ref:ref(objectNumber),value:{...value,dict:dict({...value.dict.entries,XXVerify:true})}}]});
}
test('S08-006 independent 1D and 2D fax rows round-trip both polarities',()=>{
  const cases=[];
  for(const k of [0,-1]) {
    const tif=pythonBytes(`from PIL import Image
from io import BytesIO
import sys
raw=bytes.fromhex("0000ffff00fff00f5555aaaa80010000")
image=Image.frombytes('1',(16,8),raw)
f=BytesIO()
image.save(f,format='TIFF',compression='group3' if sys.argv[1]=='0' else 'group4')
data=f.getvalue();source=Image.open(BytesIO(data))
assert source.tobytes()==raw
offset=source.tag_v2[273][0];size=source.tag_v2[279][0]
sys.stdout.buffer.write(data[offset:offset+size])`,String(k));
    for(const inverted of [false,true]) {
      const params=dict({K:k,Columns:16,Rows:8,EndOfBlock:false,EndOfLine:k===0,BlackIs1:inverted});
      const expected=Buffer.from('0000ffff00fff00f5555aaaa80010000','hex');
      const fax=raw=>make(raw,'CCITTFaxDecode',params);
      cases.push(check('S08-006-'+(k===0?'1d':'2d')+'-'+inverted,fax(tif),
        inverted?expected:expected.map(v=>v^255),[[fax(tif.subarray(0,3)),/CCITT|fax/iu]]));
    }
  }
  save('S08-006',{file,cases});
});
test('S08-007 two pages bind distinct JBIG2 raster instances to the same globals',async()=>{
  const file='comparison-38-native-image-filters.pdf';
  const x=strict(sample(file)),source=obj(x,3);
  const page=(image,contents)=>dict({...source.entries,Contents:ref(contents),
    MediaBox:[0,0,399,400],Resources:dict({XObject:dict({Shared:ref(image)})})});
  const commands=stream('q 399 0 0 400 0 0 cm /Shared Do Q');
  const material=apply(x,{objects:[
    {ref:ref(2),value:dict({...obj(x,2).entries,Kids:[ref(3),ref(12)],Count:2})},
    {ref:ref(3),value:page(9,5)},{ref:ref(12),value:page(11,13)},
    {ref:ref(5),value:commands},{ref:ref(13),value:commands},
  ]});
  const input=persist('S08-007-source',compile(material)),before=strict(input);
  const edited=keep(before,9);
  const saved=persist('S08-007-saved',compile(edited)),after=strict(saved);
  const inspect=async(a,label)=>{
    const raster=await images(a,label);
    assert.deepEqual(raster.map(i=>[i.width,i.height,i.page]),[[399,400,1],[399,400,2]]);
    assert.deepEqual(raster[0].pixels,raster[1].pixels);
    assert.ok(raster[0].pixels.filter((v,i)=>i%4===0&&v===0).length>1000);
    assert.equal(obj(a,9).dict.entries.DecodeParms.entries.JBIG2Globals.objectNumber,10);
    assert.equal(obj(a,11).dict.entries.DecodeParms.entries.JBIG2Globals.objectNumber,10);
    assert.match(raster[0].resourceId,/^pdf-image:9:0:1:/u);
    assert.match(raster[1].resourceId,/^pdf-image:11:0:2:/u);
    return raster;
  };
  const a=await inspect(before,'S08-007-input'),b=await inspect(after,'S08-007-output');
  assert.deepEqual(a.map(imageRecord),b.map(imageRecord));
  for(const p of [1,2]) {
    const external=pythonBytes(`import sys
import pymupdf
with pymupdf.open(sys.argv[1]) as doc:
 page=doc[int(sys.argv[2])-1]
 ref,=page.get_images()
 im=pymupdf.Pixmap(doc,ref[0])
 assert (im.width,im.height,im.n)==(399,400,1)
 sys.stdout.buffer.write(b''.join(bytes((v,v,v,255)) for v in im.samples))`,join(out,'S08-007-saved.pdf'),String(p));
    assert.equal(sha(external),a[p-1].sha256);
  }
  const bad=persist('S08-007-absent',forge(after.model,{objects:[{ref:ref(10),value:stream(obj(after,10).data.subarray(0,4))}]}));
  await assert.rejects(()=>images(strict(bad),'S08-007-damaged'),/JBIG2/iu);
  save('S08-007',{file,version:after.source.effectiveVersion,input:sha(input),saved:sha(saved),revision:edited.revision,
    output:b.map(imageRecord),globals:sha(obj(after,10).data),negative:sha(bad),
    source:[9,10,11].map(n=>after.objectNodes.get(n+' 0').source)});
});
test('S08-009 JPX embedded color, ignored Decode, alpha and premultiplied color',async()=>{
  const file='arlington-jpx-graphics-state/pdf20-jpx-opacity-swatches.pdf';
  const bytes=sample(file),a=strict(bytes);
  const initial=await images(a,'S08-009-input');
  const edited=keep(a,7),saved=persist('S08-009-saved',compile(edited));
  const b=strict(saved),after=await images(b,'S08-009-output');
  assert.deepEqual(initial.map(imageRecord),after.map(imageRecord));
  const tests=[];
  for (let mode=0;mode<3;mode++) {
    const item=after.find(i=>i.name==='Alpha'+mode);
    assert.equal(item.colors,'DeviceRGB');
    assert.equal(obj(b,6+mode).dict.entries.SMaskInData,mode);
    for (const [row,color] of [[0,[224,64,32]],[1,[45,185,226]]]) {
      for (let col=0;col<4;col++) {
        const rgba=item.pixel(col*18+9,row*27+13);
        tests.push({mode,row,col,rgba});
        assert.equal(rgba[3],mode===0?255:col*85);
        if (rgba[3]) assert.ok(color.every((v,k)=>Math.abs(rgba[k]-v)<=3),JSON.stringify(tests.at(-1)));
      }
    }
  }
  const withoutDecode=obj(b,6);
  const entries={...withoutDecode.dict.entries};
  delete entries.Decode;
  const cleared=apply(b,{objects:[{ref:ref(6),value:{...withoutDecode,dict:dict(entries)}}]});
  const variant=persist('S08-009-no-decode',compile(cleared));
  assert.deepEqual((await images(strict(variant),'S08-009-variant')).map(imageRecord),after.map(imageRecord));
  const invalid=stream(obj(b,7).data.subarray(0,18),obj(b,7).dict.entries);
  const bad=persist('S08-009-invalid',forge(b.model,{objects:[{ref:ref(7),value:invalid}]}));
  await assert.rejects(()=>images(strict(bad),'S08-009-damaged'),/JPEG 2000|JPX/iu);
  save('S08-009',{file,negative:sha(bad),version:b.source.effectiveVersion,revision:edited.revision,input:sha(bytes),saved:sha(saved),
    controls:sha(variant),tests,output:after.map(imageRecord),objects:[6,7,8].map(n=>b.objectNodes.get(n+' 0').source)});
});
test('S08-008 grayscale inversion and CMYK or YCCK color transform use physical DCT components',async()=>{
  const file='arlington-dct-cmyk/pdf20-dct-cmyk-ycck-color-chart.pdf';
  const a=strict(sample(file));
  const gray=pythonBytes(`from PIL import Image
import sys
im=Image.frombytes('L',(32,32),(bytes([24])*16+bytes([216])*16)*32)
im.save(sys.stdout.buffer,format='JPEG',quality=100)`);
  const swatch=stream(gray,{Type:name('XObject'),Subtype:name('Image'),ColorSpace:name('DeviceGray'),
    Width:32,Height:32,BitsPerComponent:8,Filter:name('DCTDecode')});
  const objects={Gray:ref(33),Raw:ref(6),RawControl:ref(7),Ycck:ref(12),YcckControl:ref(13)};
  const calls=Object.keys(objects).map((key,i)=>'q 32 0 0 32 '+i*32+' 0 cm /'+key+' Do Q').join('\n');
  const page=dict({...obj(a,3).entries,Contents:ref(34),Resources:dict({XObject:dict(objects)}),MediaBox:[0,0,160,32]});
  const draft=apply(a,{objects:[{ref:ref(33),value:swatch},{ref:ref(34),value:stream(calls)},{ref:ref(3),value:page}]});
  const bytes=persist('S08-008-source',compile(draft)),before=strict(bytes);
  const changes=Object.values(objects).map(id=>{
    const image=before.model.resolve(id);
    return {ref:id,value:{...image,dict:dict({...image.dict.entries,Decode:Array(id.objectNumber===33?1:4).fill([1,0]).flat()})}};
  });
  const edited=apply(before,{objects:changes}),saved=persist('S08-008-saved',compile(edited)),after=strict(saved);
  const initial=await images(before,'S08-008-before'),final=await images(after,'S08-008-after');
  const cases=[];
  for (const [n,control] of [[6,7],[12,13]]) {
    const s=obj(after,n),independent=obj(after,control);
    const target=decode(independent.data,independent.dict);
    const decoded=decode(s.data,s.dict);
    assert.equal(decoded.length,4096);
    assert.deepEqual(decoded,target);
    const parameter=s.dict.entries.DecodeParms?.entries.ColorTransform??1;
    const alternate=dict({...s.dict.entries,DecodeParms:dict({ColorTransform:1-parameter})});
    assert.notEqual(sha(decode(s.data,alternate)),sha(decoded));
    cases.push({n,control,parameter,raw:sha(decoded),source:after.objectNodes.get(n+' 0').source});
  }
  for (const [i,items] of [initial,final].entries()) {
    const get=n=>items.find(t=>t.name===n);
    for(const name of ['Raw','Ycck']) {
      assert.deepEqual(get(name).pixels,get(name+'Control').pixels);
      assert.notEqual(initial.find(item=>item.name===name).sha256,final.find(item=>item.name===name).sha256);
    }
    const left=get('Gray').pixel(8,8),right=get('Gray').pixel(24,8);
    assert.ok(left.slice(0,3).every(v=>Math.abs(v-(i?231:24))<=1));
    assert.ok(right.slice(0,3).every(v=>Math.abs(v-(i?39:216))<=1));
    cases.push({i,left,right,colors:items.map(imageRecord)});
  }
  const broken=stream(gray.subarray(0,15),swatch.dict.entries);
  const negative=persist('S08-008-invalid',forge(after.model,{objects:[{ref:ref(33),value:broken}]}));
  await assert.rejects(()=>images(strict(negative),'S08-008-damaged'),/JPEG/iu);
  save('S08-008',{file,version:after.source.effectiveVersion,input:sha(bytes),saved:sha(saved),revision:edited.revision,
    negative:sha(negative),swatches:cases});
});
