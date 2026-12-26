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
import { randomUUID } from 'node:crypto';
import { array, integer, obj, str, type Obj } from '@mokrew/contracts/json-values';
import type { DocumentEngine, Format } from '@mokrew/contracts/document-engine';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { invalid, type ProjectFile } from './mobile-files.js';

type Project=(params:Obj)=>Promise<Obj>;
async function word(project:Project) {
  const lines:string[]=[];
  let length=0,offset=0;
  const read=async(selector:Obj)=>obj((await project({view:'word-agent-ast',selector})).word);
  for (let page=0;page<30 && length<180000;page++) {
    const result=await read({scope:'body',offset,limit:100});
    for (const item of array(result.items).map(obj)) {
      let value=str(item.preview)??str(item.caption)??'';
      if (item.type==='paragraph' && (integer(item.length)??0)>value.length) {
        const chunks:string[]=[];
        for (let start=0;start<180000-length;) {
          const paragraph=await read({scope:'paragraph',id:item.id,offset:start,limit:1600});
          chunks.push(str(paragraph.text)??'');
          const next=integer(paragraph.nextOffset);
          if (!next||next<=start) break;
          start=next;
        }
        value=chunks.join('')||value;
      }
      if (item.type==='table') {
        const table=await read({scope:'table',id:item.id,limit:100});
        value+=array(table.items).map(obj).map(row=>array(row.cells).map(obj).map(c=>str(c.preview)??str(c.text)??'').join('\t')).join('\n');
      }
      length+=value.length;
      lines.push(value);
      if (length>=180000) break;
    }
    const next=integer(result.nextOffset);
    if (!next||next<=offset) break;
    offset=next;
  }
  return {type:'office',text:lines.join('\n').slice(0,180000)};
}
async function workbook(project:Project) {
  const read=async(selector:Obj)=>obj((await project({view:'xlsx-agent-ast',selector})).xlsx);
  const overview=await read({scope:'overview',limit:24});
  const sheets:Obj[]=[], summary:string[]=[];
  let characters=0,cells=0;
  for (const sheet of array(overview.items).map(obj)) {
    if (sheet.hidden || cells>=30000 || characters>=120000) continue;
    const rows:string[][]=[];
    let cursor:string|undefined;
    for (let step=0;step<100;step++) {
      const view=await read({scope:'range',sheetId:sheet.id,range:'A1:DX1500',limit:100,...cursor&&{cursor}});
      for (const cell of array(view.items).map(obj)) {
        const match=/^([A-Z]{1,2})([1-9]\d{0,3})$/u.exec(str(cell.reference)??'');
        if (!match?.[1]||!match[2]) continue;
        const row=Number(match[2])-1,col=[...match[1]].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0)-1;
        if (row>=1500 || col>=128) continue;
        const line=rows[row]??=[];
        const value=String(cell.value??'').slice(0,2000);
        line[col]=value;
        characters+=value.length;
        cells++;
      }
      cursor=str(view.nextCursor);
      if (!cursor||cells>=30000||characters>=120000) break;
    }
    const filled=Array.from(rows,row=>row?Array.from(row,cell=>cell??''):[]);
    sheets.push({name:sheet.name,rows:filled});
    if (summary.length<100) summary.push(...filled.slice(0,100).map(line=>line.join('\t')));
  }
  return {type:'office',sheets,text:summary.join('\n').slice(0,10000)};
}
function raster(bytes:Buffer) {
  return bytes.subarray(0,8).equals(Buffer.from('89504e470d0a1a0a','hex')) ||
    bytes[0]===255 && bytes[1]===216 && bytes[2]===255 || /^GIF8[79]a/u.test(bytes.toString('latin1',0,6)) ||
    bytes.toString('latin1',0,4)==='RIFF'&&bytes.toString('latin1',8,12)==='WEBP';
}
export function mobileProjection(canvas:CanvasEnvironment,provider:(format:Format)=>DocumentEngine|undefined):ProjectFile {
  return async(bytes,format,page,signal)=>{
    const rasterPage=async(content:Buffer,count:number)=>{
      if (!raster(content)||page>=count) invalid();
      const {createCanvas,loadImage}=await canvas.context(signal);
      const image=await loadImage(content);
      const longest=Math.max(image.width,image.height);
      if (!longest || image.width*image.height>50000000) invalid();
      const scale=Math.min(1,1800/longest);
      const surface=createCanvas(Math.max(1,Math.round(image.width*scale)),Math.max(1,Math.round(image.height*scale)));
      const ctx=surface.getContext('2d');
      ctx.fillStyle='#fff';
      ctx.fillRect(0,0,surface.width,surface.height);
      ctx.drawImage(image,0,0,surface.width,surface.height);
      const data=(await surface.encode('jpeg',82)).toString('base64');
      return {type:'page',data,page,index:page,count};
    };
    if (format!=='docx' && format!=='xlsx' && format!=='pdf' && format!=='pptx') return rasterPage(bytes,1);
    const engine=provider(format);
    if (!engine) invalid();
    const id=randomUUID();
    try {
      // Isolated in-memory query only. Never open an editor, record a file path, resolve
      // external document links or forward the original Office/PDF bytes to the peer.
      await engine.open({id,name:'preview.'+format,bytes,isolatedRead:true,history:[],cursor:0,cleanCursor:0},signal);
      const project=async(params:Obj)=>obj(await engine.project(id,params,signal));
      if (format==='docx') return await word(project);
      if (format==='xlsx') return await workbook(project);
      if (format==='pdf' && obj((await project({view:'security'})).access).copy===false) invalid();
      const count=integer(format==='pdf'?(await project({view:'pdf-output-origin'})).pageCount:
        obj(obj((await project({view:'pptx-agent-ast',selector:{scope:'overview',limit:1}})).pptx).slides).total);
      if (!count||page>=count) invalid();
      const image=await engine.render(id,page+1,signal);
      return await rasterPage(Buffer.from(image.bytes),count);
    } finally { engine.close(id) }
  };
}
