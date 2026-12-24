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
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { deflateSync } from 'node:zlib';
import { out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

// Author literal object streams separately from the reader under test.
const constructed = join(out,'constructed');
mkdirSync(constructed,{recursive:true});
const ref=id=>id+' 0 R';
function fixture(name,pages,labels='') {
  const objects=['','', '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>'];
  const add=value=>ref(objects.push(value));
  const kids=pages.map(page=>{
    const streams=page.map(text=>{
      const data=text===null?'opaque':deflateSync(Buffer.from(text)).toString('latin1');
      return add('<< /Length '+data.length+' /Filter /'+(text===null?'UnregisteredLocalFilter':'FlateDecode')+
        ' >>\nstream\n'+data+'\nendstream');
    });
    return add('<< /Type /Page /Parent 2 0 R /Contents ['+streams.join(' ')+'] >>');
  });
  objects[0]='<< /Type /Catalog /Pages 2 0 R '+labels+' >>';
  objects[1]='<< /Type /Pages /Kids ['+kids.join(' ')+'] /Count '+kids.length+
    ' /MediaBox [0 0 595 842] /Resources << /Font << /F 3 0 R >> >> >>';
  return writeFixture(name,objects);
}
function writeFixture(name,objects) {
  let content='%PDF-1.7\n%\xe2\xe3\xcf\xd3\n';
  let offsets='0000000000 65535 f \n';
  for(const [i,body] of objects.entries()) {
    offsets+=String(content.length).padStart(10,'0')+' 00000 n \n';
    content+=(i+1)+' 0 obj\n'+body+'\nendobj\n';
  }
  const size=objects.length+1;
  content+='xref\n0 '+size+'\n'+offsets+'trailer\n<< /Size '+size+' /Root 1 0 R >>\nstartxref\n'+content.length+'\n%%EOF\n';
  test('Rebuild '+name,()=>{
    const data=Buffer.from(content,'latin1');
    const expected=sample(name);
    assert.equal(sha(data),sha(expected));
    writeFileSync(join(constructed,name),data);
    const model=parse(data).model;
    assert.equal(model.getPages().length,parse(expected).model.getPages().length);
  });
}
const draw=(text,x=40,y=240)=>'BT /F 20 Tf '+x+' '+y+' Td ('+text+') Tj ET\n';
fixture('pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf',
  Array.from({length:1000},(_,i)=>[draw('Parcel '+String(i+1).padStart(4,'0'))]),
  '/PageLabels << /Nums [0 << /P (A) >> 1 << /P (A) >> 2 << /S /D /St 3 >>] >>');
fixture('pdf-core-mokrew-k102-fragments-20261214-a62c.pdf',[
  [draw('CANAL 42')],
  ['BT /F 20 Tf 40 240 Td '+Array.from('CANAL 42',char=>'('+char+') Tj').join(' ')+' ET\n'],
  ['BT /F 20 Tf 40 240 Td (CAN) Tj\n','(AL ) Tj\n','(42) Tj ET\n'],
  [draw('42',112)+draw('CANAL ',40)],
  [null],
  [[1,2,3].map(i=>draw('L'+i,40,540-i*30)+draw('R'+i,320,540-i*30)).join('')],
  [],
]);

const stream=(entries,content)=>{
  const data=deflateSync(Buffer.from(content,'latin1')).toString('latin1');
  return '<< '+entries+' /Length '+data.length+' /Filter /FlateDecode >>\nstream\n'+data+'\nendstream';
};
const image='/Type /XObject /Subtype /Image /Width 800 /Height 400 /BitsPerComponent 8 /ColorSpace /DeviceRGB';
const form='/Type /XObject /Subtype /Form /FormType 1 ';
const firstDraw='q 1 0 0 1 20 100 cm /Outer Do Q\n';
writeFixture('pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf',[
  '<< /Type /Catalog /Pages 2 0 R >>',
  '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 360 240] /Resources 11 0 R >>',
  '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>',
  '<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>',
  stream('',firstDraw+'q 1 0 0 1 180 100 cm /Outer Do Q\nq 20 0 0 20 10 10 cm /I Do Q\n'),
  stream('',firstDraw),
  stream(image,'\xff\x00\x00'.repeat(320000)),
  stream(image,'\x00\xff\x00'.repeat(320000)),
  stream(form+'/BBox [0 0 72 50] /Matrix [1 0 0 1 2 3] /Resources << /XObject << /Inner 10 0 R /I 8 0 R >> >>',
    'q 1 0 0 1 3 1 cm /Inner Do Q\n'),
  stream(form+'/BBox [0 0 60 40] /Resources << /XObject << /I 7 0 R /MokrewImage1 8 0 R >> >>',
    'q 80 0 0 40 0 0 cm /I Do Q\n'),
  '<< /XObject << /Outer 9 0 R /I 8 0 R /MokrewForm1 9 0 R >> >>',
]);

fixture('pdf-core-mokrew-k053-boundaries-20261214-f47c.pdf',[
  ['q 80 0 0 30 40 120 cm BI /W 4 /H 1 /CS /G /BPC 8 ID  EI  EI Q\n'+draw('AFTER IMAGE')],
  ['BT /F 12 Tf 1e2 10 Td (UNSAFE) Tj ET\n'],
  [draw('BEFORE IMAGE')+'q BI /W 5 /H 3 /CS /RGB /BPC 8 ID AB'],
  ['BX\n','14 LocalPrivate EX\n'+draw('KEEP')],
  [null],
  [draw('CLEAN')],
]);

// One source with two alternative forms of exactly the same grid.
{
  const line=(text,x,y,size=11)=>'BT /F '+size+' Tf '+x+' '+y+' Td ('+text.replace(/[()\\]/gu,'\\$&')+') Tj ET\n';
  const content=(page)=>{
    let body=line('Harbor cargo records',40,809)+line('Folio '+page,260,21);
    if(page<=3) {
      body+=line(['Invoice','Invoice (continued)','Inventory'][page-1],40,733,16);
      const rows=[
        [page===3?'Shelf':'Account','Qty',page===3?'Weight':'Amount',page===3?'Counted':'Due'],
        ...[
          [['00123','2','(42.50)','01/02/03'],['1234567890123456789','12','-13.25','2026-12-01']],
          [['00561','3','19.00','2026-12-11'],['00910','45','147.75','2026-12-12']],
          [['Bay 4','5','3.75','2026-12-12'],['Bay 9','7','9.70','2026-12-13']],
        ][page-1],
      ];
      rows.forEach((row,r)=>row.forEach((text,c)=>body+=line(text,[46,224,302,426][c],660-r*25)));
      body+=line('Approved by',46,380)+'45 362 m 275 362 l S\n';
      body+=line('Left column of prose',46,270)+line('Another passage here',320,270);
      body+=line('No quantity follows',46,251)+line('With ordinary words',320,251);
    } else {
      const xs=[40,200,280,440],ys=[610,570,530,490];
      if(page===4) {
        for(const x of xs) body+=x+' 490 m '+x+' 550 l '+x+' 550.5 m '+x+' 610 l S\n';
        for(const y of ys) body+='40 '+y+' m 250 '+y+' l 250.5 '+y+' m 440 '+y+' l S\n';
      } else for(let r=0;r<3;r++) for(let c=0;c<3;c++)
        body+=xs[c]+' '+ys[r+1]+' '+(xs[c+1]-xs[c])+' 40 re S\n';
      for(const [r,row] of [['Item','Qty','Notes'],['Crates','','Lower deck'],['Boxes','17','Ready']].entries())
        row.forEach((text,c)=>{if(text) body+=line(text,xs[c]+8,ys[r]-19)});
      body+=line('Keep dry',288,537)+'470 520 25 30 re S\n40 395 m 260 395 l S\n';
    }
    return body;
  };
  const objects=['<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [14 0 R] /DR << /Font << /F 3 0 R >> >> /DA (/F 10 Tf 0 g) >> >>',
    '<< /Type /Pages /Kids [4 0 R 6 0 R 8 0 R 10 0 R 12 0 R] /Count 5 /MediaBox [0 0 595 842] /Resources << /Font << /F 3 0 R >> >> >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>'];
  for(let i=1;i<=5;i++) {
    objects.push('<< /Type /Page /Parent 2 0 R /Contents '+ref(3+i*2)+(i===4?' /Annots [14 0 R]':'')+' >>');
    objects.push(stream('',content(i)));
  }
  objects.push('<< /Type /Annot /Subtype /Widget /FT /Tx /T (QtyInput) /V () /P 10 0 R /Rect [205 534 275 567] /F 4 >>');
  writeFixture('pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf',objects);
}

// No cross-page, lower-case hyphen continuations in the local multi-page sample set.
{
  const text=(line,x,y,size=12)=>'BT /F '+size+' Tf '+x+' '+y+' Td ('+line+') Tj ET';
  const page=(n,lines)=>[[text('Quay log',45,813),...lines,text('Page '+n+' of 3',245,18)].join('\n')];
  fixture('pdf-core-mokrew-k108-flow-20261214-6c4f.pdf',[
    page(1,[text('WATCH REPORT',45,740,20),text('Arrival time',45,648),text('Signature',342,648),
      '0.5 w 135 647 m 288 647 l S 413 647 m 545 647 l S',
      text('4.95',45,520),text('17',342,520),text('The vessel needs a trans-',45,88)]),
    page(2,[text('fer before noon.[1]',45,755),text('Figure 1. West gate',45,524,10),
      text('1. Keep the log',45,95),text('[1] Use local time.',45,58,8)]),
    page(3,[text('2. Keep the seal',45,750),text('2.1. Spare key',66,730),text('Quay log',45,453),text('End.',45,260)]),
  ]);
}

// An inactive print image and its alpha must be redacted along with the screen image.
// The unrelated thumbnail on page two must remain byte-identical after a full rewrite.
{
  const swatch=(w,h,rgb,extra='')=>stream('/Type /XObject /Subtype /Image /BitsPerComponent 8 /ColorSpace /'+
    (rgb.length===1?'DeviceGray':'DeviceRGB')+' /Width '+w+' /Height '+h+' '+extra,
    String.fromCharCode(...rgb).repeat(w*h));
  writeFixture('pdf-core-mokrew-k196-alternate-thumb-20261214-b637.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 200 120] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 5 0 R /Resources << /XObject << /Screen 6 0 R >> >> /Thumb 9 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 10 0 R /Resources << >> /Thumb 11 0 R >>',
    stream('','q 160 0 0 80 20 20 cm /Screen Do Q\n'),
    swatch(16,8,[198,56,42],'/Alternates [<< /Image 7 0 R /DefaultForPrinting true >>]'),
    swatch(24,12,[40,48,203],'/SMask 8 0 R'),
    swatch(24,12,[170]),
    swatch(5,3,[235,70,103]),
    stream('','q 0.2 0.7 0.8 rg 0 0 200 120 re f Q\n'),
    swatch(5,3,[51,179,204]),
  ]);
}

// A contradictory bfchar, U+FFFD, duplicate reverse candidates, a surrogate
// pair, a combining cluster, a ligature and an overlapping bfrange.
{
  const mappings=['41 0041','41 0042','42 FFFD','43 0043','44 0043','45 D83DDE00',
    '46 0065','47 0301','48 00660069','49 0049','4A 004A','4B 004B'];
  const cmap=['/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
    '/CIDSystemInfo << /Registry (Local) /Ordering (Test) /Supplement 0 >> def',
    '/CMapName /Local-Conflicts def','/CMapType 2 def','1 begincodespacerange','<00> <FF>','endcodespacerange',
    mappings.length+' beginbfchar',...mappings.map(row=>'<'+row.replace(' ','> <')+'>'),'endbfchar',
    '1 beginbfrange','<49> <49> <004A>','endbfrange','endcmap','CMapName currentdict /CMap defineresource pop','end','end',''].join('\n');
  const contents=['41','42','44434A','4546474A','48','49','4A4B'].map((hex,i)=>
    'BT /F 18 Tf 24 '+(222-i*31)+' Td <'+hex+'> Tj ET').join('\n')+'\n';
  writeFixture('pdf-core-mokrew-k082-conflict-20261214-6f4d.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 258] /Resources << /Font << /F 4 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding /ToUnicode 6 0 R >>',
    stream('',contents),stream('',cmap),
  ]);
}

// Page state is continuous across /Contents. A malformed form cannot pop
// the parent's q, alter its text state or leave its own stack open.
{
  const base='0.13 0.25 0.41 rg 2 w BT /F 12 Tf 1 Tc 20 185 Td (ROOT) Tj ET\n';
  const inner='q 1 0 0 1 10 20 cm 1 0 0 rg 4 w /Fade gs BT /F 14 Tf 2 Tc 20 120 Td (INNER) Tj ET\n';
  const rest='/Badge Do BT 20 70 Td (RESUME) Tj ET 25 80 m 35 80 l S Q BT 20 40 Td (AFTER) Tj ET 25 25 m 35 25 l S\n';
  writeFixture('pdf-core-mokrew-k063-form-stack-20261214-9db8.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 320 220] /Resources 6 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents [7 0 R 8 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 9 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 10 0 R >>',
    '<< /Font << /F 11 0 R >> /XObject << /Badge 12 0 R >> /ExtGState << /Fade << /ca 0.55 /CA 0.8 >> >> >>',
    stream('',base+inner),stream('',rest),stream('','Q q 0 1 0 rg BT /F 9 Tf 20 22 Td (LEAK) Tj ET\n'),stream('',base),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>',
    stream('/Type /XObject /Subtype /Form /BBox [0 0 200 200] /Resources << /Font << /F 13 0 R >> >>',
      'Q 0 0 1 rg BT /F 10 Tf 5 Tc 20 100 Td (BADGE) Tj ET q 2 0 0 2 0 0 cm 7 w\n'),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
  ]);
}

// A self reference, an acyclic chain deeper than the form limit, and a normal page.
{
  const form = n=>stream('/Type /XObject /Subtype /Form /BBox [0 0 64 64] /Resources << /XObject << /N '+ref(n)+' >> >>','/N Do\n');
  const page = n=>'<< /Type /Page /Parent 2 0 R /Resources << /XObject << /N '+ref(n)+' >> >> /Contents 6 0 R >>';
  writeFixture('pdf-core-mokrew-k059-form-loop-20261214-11bc.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 64 64] >>',
    page(7),page(8),page(24),stream('','/N Do\n'),form(7),
    ...Array.from({length:16},(_,i)=>form(i+9)),
    stream('/Type /XObject /Subtype /Form /BBox [0 0 64 64]','0.25 g 6 6 24 24 re f\n'),
  ]);
}

// ActualText is a semantic label for vector outlines, never a writable string
// operand. Repeat the same paths without a label, next to an unrelated shape.
{
  const hi='0 0 m 0 20 l 4 20 l 4 12 l 12 12 l 12 20 l 16 20 l 16 0 l 12 0 l 12 8 l 4 8 l 4 0 l h '+
    '20 0 m 20 4 l 24 4 l 24 16 l 20 16 l 20 20 l 32 20 l 32 16 l 28 16 l 28 4 l 32 4 l 32 0 l h f';
  const program=['BT /F 12 Tf 15 200 Td (CANAL) Tj 68 0 Td 0 0 1 rg /B 16 Tf (42) Tj ET',
    '/Span << /Lang (fr-FR) >> BDC BT 0.6 0 0 rg /F 10 Tf 128 200 Td (rue) Tj ET EMC',
    'BT 3 Tr /F 10 Tf 15 170 Td (INVISIBLE) Tj 0 Tr ET',
    'q 0 g 1 0 0 1 15 120 cm /Span << /ActualText (HI) /Lang (en-US) >> BDC '+hi+' EMC Q',
    'q 0 g 1 0 0 1 15 80 cm '+hi+' Q','0.8 g 121 76 30 30 re f',
    'q 90 0 0 34 15 20 cm /Scan Do Q'].join('\n')+'\n';
  writeFixture('pdf-core-mokrew-k024-text-sources-20261214-c191.pdf',[
    '<< /Type /Catalog /Pages 2 0 R /Lang (en) >>','<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 240] /Resources << /Font << /F 4 0 R /B 5 0 R >> /XObject << /Scan 7 0 R >> >> /Contents 6 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>',
    stream('',program),stream('/Type /XObject /Subtype /Image /Width 3 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8',
      Buffer.from([0,255,120,40,105,240])),
  ]);
}

// 12 pt advances. The fifth cell starts at +48 pt. Every obstacle
// begins at +50 pt except the left-hand control on the shaded background.
{
  const content=draw('AA',40,730)+draw('COLUMN',90,730)
    +draw('BB',40,650)+'0 g 90 645 3 23 re f\n'
    +'BT /F 20 Tf 0 1 -1 0 300 500 Tm (CC) Tj ET\n280 550 25 8 re f\n'
    +'BT /F 20 Tf 1 0.25 0 1 40 470 Tm (DD) Tj ET\nq 26 0 0 36 90 480 cm /Scan Do Q\n'
    +draw('EE',545,380)+draw('FF',40,290)
    +'q 0.8 g 31 162 460 42 re f Q\n'+draw('GG',40,175)+draw('SAFE',360,175)
    +'BT /F 20 Tf 40 70 Td (HH) Tj (J) Tj ET\n'+draw('END',102,70);
  writeFixture('pdf-core-mokrew-k099-text-clearance-20261214-ba49.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F 4 0 R >> /XObject << /Scan 6 0 R >> >> /Contents 5 0 R /Annots [7 0 R] >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>',
    stream('',content),stream('/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8',
      Buffer.from([0,255,120,40])),
    '<< /Type /Annot /Subtype /Link /Rect [90 285 160 310] /Dest [3 0 R /Fit] /Border [0 0 1] /P 3 0 R >>',
  ]);
}

// Exact horizontal boundaries and a continuous style run with both signs of Ts.
{
  const program=[
    'BT /F 20 Tf 48 655 Td (AA B) Tj ET',
    'BT /B 20 Tf 48 520 Td (CC ) Tj /I 20 Tf (D) Tj ET',
    'q BT /B 20 Tf 0.25 Tc 0.7 0 0 rg 48 352 Td (BOLD) Tj',
    '/I 18 Tf 0 Tc 0 0.25 0.8 rg (ink) Tj',
    '/F 22 Tf 22 Ts 0.1 0.42 0 rg (2) Tj /F 20 Tf -18 Ts (j) Tj',
    '/B 40 Tf 0 Ts 0 g (BIG) Tj ET Q',
    'BT /F 12 Tf 48 65 Td (Stable footer 095) Tj ET','',
  ].join('\n');
  const courier=style=>'<< /Type /Font /Subtype /Type1 /BaseFont /Courier'+style+' /Encoding /WinAnsiEncoding >>';
  writeFixture('pdf-core-mokrew-k095-rise-lines-20261214-ff36.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 480 720] /Resources << /Font << /F 4 0 R /B 5 0 R /I 6 0 R >> >> /Contents 7 0 R >>',
    courier(''),courier('-Bold'),courier('-Oblique'),stream('',program),
  ]);
}

// Filled cells, a cross-column operand, a directory, controls and export literals.
{
  const objects=['','', '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>'];
  const kids=Array.from({length:8},(_,i)=>ref(4+i*2));
  objects[0]='<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [20 0 R 21 0 R] /DR << /Font << /F 3 0 R >> >> /DA (/F 10 Tf 0 g) >> >>';
  objects[1]='<< /Type /Pages /Kids ['+kids.join(' ')+'] /Count 8 /MediaBox [0 0 540 720] /Resources << /Font << /F 3 0 R >> >> >>';
  const xs=[40,200,300,460],ys=[630,590,550,510];
  const line=(x,y,s)=>'BT /F 10 Tf '+x+' '+y+' Td ('+s.replace(/[()\\]/gu,'\\$&')+') Tj ET\n';
  for(let n=1;n<=8;n++){
    let body='';
    const write=(rows,xs=[46,206,306])=>{
      for(const [r,row] of rows.entries())for(const [c,word] of row.entries())if(word!==null){
        body+=line(xs[c],607-r*40,word);
      }
    };
    if(n===1){
      for(let r=0;r<3;r++)for(let c=0;c<3;c++){
        body+='q '+(.72+.06*((r+c)%4))+' g '+xs[c]+' '+ys[r+1]+' '+(xs[c+1]-xs[c])+' 40 re f Q\n';
      }
      write([['Item','Qty','Note'],['Crates','  ','Hold'],['Boxes',null,'Ready']]);
      body+='35 340 160 64 re S 210 360 m 418 360 l S\n'+line(33,26,'Printed ledger');
    }else if(n>=4&&n<=6){
      const pages={
        4:[['Product','Price'],['Ticket','$9.90'],['Guide','$14.95']],
        5:[['Contents','Page'],['Part A ...........','1'],['Part B ...........','9']],
        6:[['Item','Qty','Amount'],['Held','12','4.25']],
      };
      write(pages[n]);
    }else{
      for(const x of xs)body+=x+' 510 m '+x+' 630 l S\n';
      for(const y of ys)body+='40 '+y+' m 460 '+y+' l S\n';
      if(n===2||n===3){
        write([['Item','Qty','Note'],[null,null,'Held'],['B','45','OK']]);
        body+=line(n===2?182:185,567,'ABC123');
      }else if(n===7){
        write([['Item','Qty','Sign'],['Parcel',null,'Initial'],['Paper',null,'________']]);
      }else{
        write([['ID','Amount','Memo'],['000001','-27.50','=2+3'],['123456789012345678','18.25','+SUM(1,2)']]);
        body+=line(306,517,'2026-12-14');
      }
    }
    objects.push('<< /Type /Page /Parent 2 0 R /Contents '+ref(3+n*2)+(n===7?' /Annots [20 0 R 21 0 R]':'')+' >>');
    objects.push(stream('',body));
  }
  objects.push('<< /Type /Annot /Subtype /Widget /FT /Tx /T (QtyField) /V () /Rect [206 554 293 585] /P 16 0 R /F 4 >>',
    '<< /Type /Annot /Subtype /Widget /FT /Sig /T (SignHere) /Rect [303 554 452 585] /P 16 0 R /F 4 >>');
  writeFixture('pdf-core-mokrew-k115-table-boundaries-20261214-63a9.pdf',objects);
}

// Oblique mirrored image, a cubic path, a clip and an unrelated blue neighbor.
{
  const pageOps=[
    'BT /F 12 Tf 24 445 Td (NEIGHBOR) Tj ET',
    'q -96 -28 36 77 193 290 cm /Tile Do Q',
    'q 1 0 0 RG 2 w [6 3] 0 d 30 80 m 80 170 140 30 200 100 c S Q',
    'q 300 80 110 80 re W n 0 1 0 rg 260 20 200 200 re f Q',
    '0 0 1 rg 300 30 110 10 re f',
  ].join('\n');
  writeFixture('pdf-core-mokrew-k135-oblique-objects-20261214-25de.pdf',[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 4 0 R /MediaBox [0 0 540 480] /Resources << /XObject << /Tile 5 0 R >> /Font << /F 6 0 R >> >> >>',
    stream('',pageOps),stream('/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
      String.fromCharCode(255,0,0,0,255,0,0,0,255,255,255,0)),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>',
  ]);
}

test('Rebuild seven font, reading order and form files',() => {
  const inputs = join(out,'originals');
  const directory = mkdtempSync(join(out,'fields-'));
  mkdirSync(inputs,{recursive:true});
  const names = [
    'pdf-core-mokrew-k028-password-widgets-20261214-c82a.pdf',
    'pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf',
    'pdf-core-mokrew-k086-missing-gid-20261214-f934.pdf',
    'pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf',
    'pdf-core-mokrew-k106-reading-order-20261214-1c86.pdf',
    'pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf',
    'pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf',
  ];
  for (const name of names) writeFileSync(join(inputs,name),sample(name));
  const helper=fileURLToPath(new URL('./support/construct-fields.py',import.meta.url));
  const result=JSON.parse(execFileSync(verifier,[helper,directory,inputs]));
  assert.deepEqual(Object.keys(result).sort(),names);
  const files=names.map(name=>{
    const bytes=readFileSync(join(directory,name));
    const original=sample(name);
    assert.equal(parse(bytes).pages.length,parse(original).pages.length);
    const changes=result[name];
    if (!changes.length) assert.equal(sha(bytes),sha(original));
    return {name,original:sha(original),generated:sha(bytes),changes};
  });
  save('constructed-fields',files);
});
