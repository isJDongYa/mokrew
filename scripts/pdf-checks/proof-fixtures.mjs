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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {writeFileSync} from 'node:fs';
import {join, basename} from 'node:path';
import {deflateSync} from 'node:zlib';
import {out, sample, sha, parse} from './support/runtime.mjs';
import {dict, name, modelFile} from './support/model-file.mjs';

// A deterministic byte-level reference for streams with deliberate whitespace and raw samples.
const ascii = value => Buffer.from(value, 'ascii');
const stream = (body, entries = '') => {
  const data = typeof body === 'string' ? ascii(body) : body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`), data, ascii('\nendstream')]);
};

function file(version, objects) {
  const head = Buffer.from(`%PDF-${version}\n%\xe2\xe3\xcf\xd3\n`, 'latin1');
  const parts = [head];
  let offset = head.length;
  const offsets = [0];
  objects.forEach((value, index) => {
    offsets.push(offset);
    const bytes = Buffer.concat([ascii(`${index + 1} 0 obj\n`), typeof value === 'string' ? ascii(value) : value, ascii('\nendobj\n')]);
    parts.push(bytes);
    offset += bytes.length;
  });
  const body = Buffer.concat(parts);
  const id = sha(body).slice(0, 32);
  const xref = offsets.slice(1).map(value => String(value).padStart(10, '0') + ' 00000 n \n').join('');
  const trailer = ascii(`xref\n0 ${offsets.length}\n0000000000 65535 f \n${xref}trailer
<< /Size ${offsets.length} /Root 1 0 R /ID [<${id}> <${id}>] >>
startxref\n${offset}\n%%EOF\n`);
  return Buffer.concat([body, trailer]);
}

function check(path,bytes){
  const registered=sample(path);
  writeFileSync(join(out,basename(path)),bytes);
  assert.equal(sha(bytes),sha(registered),path);
  assert.ok(parse(bytes).pages.length);
}

test('Rebuild named process screens without changing the source PDF',()=>{
  const raw = (body, entries = '') => ascii(`<< ${entries} /Length ${Buffer.byteLength(body)} >>\nstream\n${body}endstream`);
  const page = (state, extra = '', contents = 7) => `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 100]
  /Resources << /ExtGState << /PressScreen ${state} 0 R >> ${extra} >> /Contents ${contents} 0 R >>`;
  const screen = frequency => `<< /Type /Halftone /HalftoneType 1 /Frequency ${frequency} /Angle 0 /SpotFunction /Round >>`;
  const state = named => `<< /Type /ExtGState /HT << /Type /Halftone /HalftoneType 5
  /HalftoneName (Process printing screens) /Default 10 0 R ${named} >> >>`;

  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 4 /Kids [3 0 R 4 0 R 5 0 R 6 0 R] >>',
    page(8),
    page(9),
    page(8),
    page(8, '/XObject << /UnsupportedForm 13 0 R >>', 12),
    raw('/PressScreen gs\nq\n0.5 0 0 0 k 15 10 65 80 re f\nQ\n0 0 0 0.5 k 165 10 60 80 re f\n'),
    state('/Cyan 11 0 R'),
    state(''),
    screen(21),
    screen(53),
    raw('/PressScreen gs\n/UnsupportedForm Do\n'),
    raw('0.5 0 0 0 k 15 10 65 80 re f\n', '/Type /XObject /Subtype /Form /BBox [0 0 240 100] /Resources << >>'),
  ];
  check('arlington-process-screen-proof/pdf15-type5-process-screen-proof.pdf',file('1.5',objects));
});

test('Rebuild fixed origins and separate black generation from undercolor removal',()=>{
  const write=(name,version,objects)=>check(join('arlington-process-screen-state',name),file(version,objects));
  const catalog = '<< /Type /Catalog /Pages 2 0 R >>';
  const pageTree = references => `<< /Type /Pages /Count ${references.length} /Kids [${references.map(id=>id+' 0 R').join(' ')}] >>`;
  const page = (contents, states) => `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 100]
  /Resources << /ProcSet [/PDF] /ExtGState << ${states} >> >> /Contents ${contents} 0 R >>`;
  const halftone = key => `<< /Type /Halftone /HalftoneType 5 /Default ${key} 0 R >>`;
  const round = frequency => `<< /Type /Halftone /HalftoneType 1 /Frequency ${frequency} /Angle 0 /SpotFunction /Round >>`;
  const paintLeft = '.5 0 0 0 k 15 10 90 80 re f\n';
  const paintRight = '.5 0 0 0 k 135 10 90 80 re f\n';
  const origins = '/Screen 9 0 R /Phase 11 0 R /Zero 12 0 R';
  const withOrigin = '/Screen gs /Zero gs\nq 1 0 0 1 1 0 cm /Phase gs 1 0 0 1 -1 0 cm\n'+paintLeft+'Q\n'+paintRight;
  const noOrigin = '/Screen gs /Zero gs\n'+paintLeft+paintRight;
  write('pdf20-halftone-origin-frozen-ctm.pdf','2.0',[
    catalog, pageTree([3,4,5]),
    page(6, origins), page(7,origins), page(8,origins),
    stream(withOrigin), stream(noOrigin), stream(withOrigin),
    `<< /Type /ExtGState /HT ${halftone(10)} >>`,
    round(36),
    '<< /Type /ExtGState /HTO [.75 .75] >>',
    '<< /Type /ExtGState /HTO [0 0] >>',
  ]);
  const curves = '/Plate 7 0 R';
  const curve = (range, bytes) => stream(Buffer.from(bytes),`/FunctionType 0 /Domain [0 1] /Range [0 ${range}] /Size [2] /BitsPerSample 16`);
  write('pdf12-black-generation-undercolor-removal.pdf','1.2',[
    catalog, pageTree([3,4]),
    page(5,curves), page(6,curves),
    stream('/Plate gs .75 .5 .25 rg 15 10 90 80 re f\n'),
    stream('/Plate gs .125 .375 .625 .25 k 15 10 90 80 re f\n'),
    `<< /Type /ExtGState /BG 9 0 R /UCR 10 0 R /HT ${halftone(8)} >>`,
    round(36),
    curve(1,[0,0,255,255]),
    curve(.5,[0,0,255,255]),
  ]);
});

test('Rebuild a compressed stencil and soft mask',()=>{
  const stencil=entries=>stream(deflateSync(Buffer.alloc(8,0x0f)),
    `/Type /XObject /Subtype /Image /Width 8 /Height 8 /ImageMask true /BitsPerComponent 1 /Filter /FlateDecode ${entries}`);
  const gray=Buffer.alloc(16*16,255);
  gray.fill(128,0,16*8);
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 11 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 263 112] /Resources << /XObject << /Stencil 5 0 R >> /ExtGState << /Reduced 8 0 R /Active 9 0 R >> >> /Contents 4 0 R >>',
    stream('0.9 g 0 0 263 112 re f\n'
      +'q /Reduced gs 70 0 0 75 10 15 cm 0.75 0.25 0.125 rg /Stencil Do Q\n'
      +'q /Active gs\nq 70 0 0 75 91 15 cm 0.125 0.50 0.75 rg /Stencil Do Q\n'
      +'q 0.125 0.50 0.75 rg 173 15 35 75 re f Q\nQ\n'),
    stencil('/SMask 6 0 R'),
    stream(deflateSync(gray),'/Type /XObject /Subtype /Image /Width 16 /Height 16 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode'),
    stencil(''),
    '<< /Type /ExtGState /ca 0.75 >>',
    '<< /Type /ExtGState /SMask << /Type /Mask /S /Alpha /G 10 0 R >> >>',
    stream('1 g 173 15 70 35 re f\n','/Type /XObject /Subtype /Form /BBox [0 0 263 112] /Resources << >> /Group << /S /Transparency /CS /DeviceGray /I true >>'),
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 88 60] /Resources << /XObject << /Plain 7 0 R >> >> /Contents 12 0 R >>',
    stream('0.25 g 10 12 52 35 re f\nq 28 0 0 28 15 16 cm 0.75 0.25 0.125 rg /Plain Do Q\n'),
  ];
  check('arlington-stencil-soft-mask/pdf20-stencil-soft-mask.pdf',file('2.0',objects));
});

test('Rebuild calibrated page axes and their appearance resources',()=>{
  const {add,replace:set,stream,finish}=modelFile();
  const catalog=add(null),pages=add(null),first=add(null),second=add(null);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
  const res=dict({Font:dict({F1:font})});
  const format=(unit,factor,values={})=>dict({Type:name('NumberFormat'),U:unit,C:factor,...values});
  const metric=add(dict({Type:name('Measure'),Subtype:name('RL'),R:'X 1 pt = 0.05 m, Y 1 pt = 2 cm',
    X:[add(format('m',.05)),format('cm',100)],Y:[format('cm',2)],CYX:.01,O:[50,50],
    D:[format('m',1),add(format('cm',100,{F:name('D'),D:100,FD:true,RD:'.',RT:',',PS:' ',SS:''}))],
    A:[format('m^2',1)],T:[format('deg',1,{F:name('R')})],S:[format('ratio',1)]}));
  const customary=add(dict({Type:name('Measure'),Subtype:name('RL'),R:'1 pt = 1/16 ft',
    X:[format('ft',.0625),format('in',12)],D:[format('ft',1),format('in',12,{F:name('F'),D:16})],
    A:[format('ft^2',1)]}));
  const incomparable=add(dict({Type:name('Measure'),Subtype:name('RL'),R:'X 1 pt = 1 s, Y 1 pt = 1 degC',
    X:[format('s',1)],Y:[format('degC',1)],D:[format('s',1)],A:[format('s^2',1)]}));
  const text=(x,y,size,value)=>'BT /F1 '+size+' Tf 1 0 0 1 '+x+' '+y+' Tm ('+value.replace(/[()\\]/gu,'\\$&')+') Tj ET\n';
  function appearance(box,coordinates,closed,caption) {
    const translated=coordinates.map((value,index)=>value-box[index%2]);
    let body='q 0.15 0.38 0.66 RG 0.15 0.29 0.51 rg 3 w '+translated.slice(0,2).join(' ')+' m\n';
    for(let index=2;index<translated.length;index+=2) body+=translated.slice(index,index+2).join(' ')+' l\n';
    body+=(closed ? 'h S\n' : 'S\n')+text(5,Math.max(15,box[3]-box[1]-19),12,caption)+'Q\n';
    return stream(body,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,box[2]-box[0],box[3]-box[1]],Resources:res});
  }
  const mark=(page,type,title,box,coordinates,measure,caption)=>add(dict({
    Type:name('Annot'),Subtype:name(type),P:page,Rect:box,NM:title,Contents:title,F:4,
    ...(type==='Line' ? {L:coordinates} : {Vertices:coordinates}),
    Measure:measure,IT:name(type+'Dimension'),AP:dict({N:appearance(box,coordinates,type==='Polygon',caption)}),
  }));
  const records=[
    mark(first,'Line','Metric distance',[86,445,376,586],[100,460,160,540],metric,'3 m 40.00 cm'),
    mark(first,'Polygon','Metric area',[86,205,376,399],[100,230,220,230,220,350,100,350],metric,'14.4 m^2'),
    mark(second,'PolyLine','Fractional units',[86,429,388,555],[100,450,115,450,122.5,450],customary,'1 ft 4 7/8 in'),
    mark(second,'Line','Unknown axis conversion',[86,210,388,337],[100,230,200,290],incomparable,'Independent variables'),
  ];
  function page(ref,title,caption,items,scopes) {
    const content='0.1 0.20 0.36 rg 0 684 612 108 re f\n1 1 1 rg\n'+text(45,739,25,title)+text(45,709,11,caption);
    set(ref,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,612,792],Resources:res,Contents:stream(content),Annots:items,
      VP:scopes.map(([label,measure])=>dict({Type:name('Viewport'),Name:label,BBox:[43,130,570,630],Measure:measure}))}));
  }
  page(first,'Rectilinear calibration','Independent horizontal and vertical scales combined through CYX',records.slice(0,2),[['Survey coordinates',metric]]);
  page(second,'Formatting and independent units','Mixed lengths and an intentionally incomparable axis pair',records.slice(2),[['Fractional measurement',customary],['Independent pins',incomparable]]);
  set(pages,dict({Type:name('Pages'),Count:2,Kids:[first,second]}));
  set(catalog,dict({Type:name('Catalog'),Pages:pages}));
  check('pdf-77-calibrated-rectilinear-measurement.pdf',finish(catalog,undefined,undefined,'1.7'));
});
