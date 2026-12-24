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
import { benchTab, press, profile } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas} from '@napi-rs/canvas';
import {checkPdfDocxConversionDesktop,pdfDocxConversionFixtures,reopenConvertedOffice} from './check-pdf-docx-conversion-desktop.mjs';
import {checkPdfXlsxConversionDesktop,pdfXlsxConversionFixtures} from './check-pdf-xlsx-conversion-desktop.mjs';
import {tool,page,owner} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep,exposePdfRibbonCommand as expose} from './check-pdf-local-desktop.mjs';
import {checkPdfPptxConversionDesktop,pdfPptxConversionFixtures} from './check-pdf-pptx-conversion-desktop.mjs';

export {pdfDocxConversionFixtures,pdfXlsxConversionFixtures,pdfPptxConversionFixtures};
function choose(ctx,compact){
  const {checkSize,record}=profile(ctx,compact);
  return async caption=>{
    await ctx.resize(1460,980);
    await checkSize();
    await benchTab(ctx,'转换');
    const control=await expose(ctx,caption);
    await record('before-conversion',undefined,{caption});
    const point=await press(ctx,control);
    await ctx.until(()=>ctx.evaluate('!!'+ctx.ui('.form-popover input[aria-label="转换页码范围"]')),'conversion input');
    await record('configure-conversion',point,{caption});
  };
}
const inspect=(dir,file,code)=>{
  const program='import json,sys\nfrom pathlib import Path\nfile=Path(sys.argv[1])\n'+code;
  writeFileSync(join(dir,'independent.py'),program);
  const report=execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',program,join(dir,file)],{encoding:'utf8'});
  writeFileSync(join(dir,'independent.json'),report);
  console.log(report);
};
function driver(ctx){
  const {activeDocument,host,hit,until}=ctx;
  const send=async(name,data={})=>host.runtime.dispatch('document.'+name,{id:await activeDocument(),...data});
  const status=()=>send('status');
  const mode=async()=>{
    if((await status()).mode!=='edit')await hit('edit the converted Office document','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','edit converted document');
  };
  const apply=async command=>send('command',{revision:(await status()).revision,command});
  const cycle=async(file,surface,check)=>{
    await check(true);
    for(const label of ['撤销','重做']){
      await hit('converted output '+label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
      await check(label==='重做');
    }
    await ctx.saveDocument();
    await reopenConvertedOffice(ctx,file,surface);
    await check(true);
    copyFileSync(join(ctx.project,file),join(ctx.savedChecklistSamples,'edited-'+file));
    await ctx.shot('pdf-'+file.slice(-4)+'-edit-reopened');
  };
  return {send,status,mode,apply,cycle};
}

export async function wordPicture(ctx,compact=false){
  const {activeDocument,project,savedChecklistSamples:dir,evaluate,ui,until}=ctx;
  const fixture=pdfDocxConversionFixtures[0],file=fixture.replace(/\.pdf$/u,'.docx');
  const paper='.document-pages[data-word-pages] .office-page';
  const {send,status,mode,apply,cycle}=driver(ctx);
  const src=join(project,fixture);
  const original=readFileSync(src);
  await owner(ctx);
  await checkPdfDocxConversionDesktop(ctx,async()=>{
    const id=await activeDocument();
    const count=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'objects',page:1}})).content.items.filter(item=>item.type==='image').length;
    assert.equal(await count(),0);
    const canvas=createCanvas(96,42),g=canvas.getContext('2d');
    g.fillStyle='#227094';g.fillRect(0,0,96,42);
    g.fillStyle='#f0c326';g.fillRect(15,6,18,26);
    const added=canvas.toBuffer('image/png');
    writeFileSync(join(dir,'figure.png'),added);
    const edit={operation:'addImage',pageNumber:1,x:66,y:59,width:96,mimeType:'image/png',dataBase64:added.toString('base64')};
    await tool(ctx,'document_edit',{id,revision:(await status()).revision,edit});
    assert.equal(await count(),1);
    await historyStep(ctx,'撤销',0);assert.equal(await count(),0);
    await historyStep(ctx,'重做',1);assert.equal(await count(),1);
    assert.deepEqual(readFileSync(src),original);
    await ctx.saveDocument();
    copyFileSync(src,join(dir,'with-figure.pdf'));
    await ctx.reopenSavedOffice(fixture,page(1));
    assert.equal(await count(),1);
    await mode();
    await ctx.shot('pdf-88-figure-on-saved-copy');
  },choose(ctx,compact));
  const query=async()=>(await send('preview')).content.word;
  await mode();
  const before=await query(),block=before.blocks.find(b=>b.text?.startsWith('Gate 2 '));
  const replacement='Gate 2 opens at noon.';
  await apply({kind:'word.setParagraph',paragraphId:block.id,runs:[{text:replacement}]});
  await cycle(file,paper,after=>until(async()=>{
    const current=await query();
    const text=current.blocks.filter(b=>b.type!=='image').map(b=>b.text);
    const prior=before.blocks.filter(b=>b.type!=='image').map(b=>after&&b.id===block.id?replacement:b.text);
    return current.blocks.filter(b=>b.type==='image').length===1&&JSON.stringify(text)===JSON.stringify(prior)&&
      await evaluate(ui(paper)+'?.innerText.includes('+JSON.stringify(after?replacement:block.text)+')');
  },'retained illustration and selected paragraph '+after));
  assert.deepEqual(readFileSync(src),readFileSync(join(dir,'with-figure.pdf')));
  inspect(dir,file,String.raw`from docx import Document
import zipfile,hashlib
def media(p):
 with zipfile.ZipFile(p) as z:
  return {n:hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith('word/media/')}
after=file.with_name('edited-'+file.name)
a,b=Document(file),Document(after)
assert len(a.inline_shapes)==len(b.inline_shapes)==1
assert media(file)==media(after) and len(media(file))==1
assert [(p.style.name,p.text) for p in b.paragraphs if p.style and p.style.name.startswith('Heading')]==[('Heading 1','Harbor operations'),('Heading 2','Departure')]
assert [(p.text,q.text) for p,q in zip(a.paragraphs,b.paragraphs,strict=True) if p.text!=q.text]==[('Gate 2 stays closed until the second watch arrives.','Gate 2 opens at noon.')]
print(json.dumps(dict(media=media(file),blocks=[(p.style and p.style.name,p.text) for p in b.paragraphs])))`);
}

export async function computeCells(ctx,compact=false){
  const {project,savedChecklistSamples:dir,evaluate,ui,until}=ctx;
  const fixture=pdfXlsxConversionFixtures[0],file=fixture.replace(/\.pdf$/u,'.xlsx');
  const initial=readFileSync(join(project,fixture));
  const {send,mode,apply,cycle}=driver(ctx);
  const grid=cell=>'.worksheet-grid td[data-cell="'+cell+'"] .worksheet-cell-text';
  await checkPdfXlsxConversionDesktop(ctx,choose(ctx,compact));
  await mode();
  const sheet=(await send('preview',{view:'workbench'})).content.workbook.sheets[0].id;
  await apply({kind:'sheet.setCell',sheet,cell:'B5',value:null,formula:{kind:'normal',text:'SUM(B3:B4)'}});
  await cycle(file,grid('B3'),after=>until(()=>evaluate('('+ui(grid('B5'))+'?.textContent??"").trim()==='+JSON.stringify(after?'61.5':'')),'sum of converted numbers '+after));
  assert.deepEqual(readFileSync(join(project,fixture)),initial);
  inspect(dir,file,String.raw`from openpyxl import load_workbook
source=load_workbook(file)
after=file.with_name('edited-'+file.name)
edit=load_workbook(after)
expected=[['Harbor manifest','Vessel','Crates','Code','Gannet',24,'0042',37.5,'=2+3'],['Vessel','Depth','Tide','Skua',5.25,'High','Tern',-3,'Low']]
cells=[]
for src,dst,values in zip(source,edit,expected,strict=True):
 rows=[c for row in src for c in row if c.value is not None]
 assert [c.value for c in rows]==values and len(rows)==9
 assert all((dst[c.coordinate].value,dst[c.coordinate].data_type)==(c.value,c.data_type) for c in rows)
 assert sorted(map(str,src.merged_cells.ranges))==sorted(map(str,dst.merged_cells.ranges))
 cells.extend([src.title,c.coordinate,c.value,c.data_type] for c in rows)
a=edit.worksheets[0]
assert sorted(map(str,a.merged_cells.ranges))==['A1:C1','A3:A4']
assert a['B3'].data_type==a['B4'].data_type=='n'
assert a['C3'].data_type==a['C4'].data_type=='s'
assert a['B5'].value=='=SUM(B3:B4)'
print(json.dumps(dict(cells=cells,merges=sorted(map(str,a.merged_cells.ranges)),formula=a['B5'].value)))`);
}

export const wordNarrow=ctx=>wordPicture(ctx,true);
export const cellsNarrow=ctx=>computeCells(ctx,true);
export const slidesWide=ctx=>checkPdfPptxConversionDesktop(ctx,choose(ctx,false));
export const slidesNarrow=ctx=>checkPdfPptxConversionDesktop(ctx,choose(ctx,true));
