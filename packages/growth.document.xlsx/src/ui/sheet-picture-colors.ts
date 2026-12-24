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
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {picturePreview} from './sheet-drawing-source.js';
import {effectMenu} from './sheet-object-format.js';
import {standardColors} from './sheet-format-pickers.js';
import {localPanel} from './sheet-local-panels.js';

import {originals} from './sheet-picture-bitmap.js';

function transparentColor(tools:OfficeTools,anchor:HTMLElement,image:HTMLImageElement,color:string,apply:(value:string|null)=>Promise<unknown>){
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const source=element('img');
  source.src=originals.get(image)??image.currentSrc;
  source.alt=t('点击原图选择一种颜色','Pick one color from the original picture');
  source.style.cssText='width:100%;height:auto;max-height:45vh;cursor:crosshair';
  const picker=input(t('透明色','Transparent color'),color||'#ffffff','color');
  const panel=localPanel(tools,anchor,t('设置透明色','Set transparent color'),t('应用','Apply'),async()=>{
    await apply(picker.value);panel.close();
  });
  const clear=button(t('取消透明色','Clear transparent color'),()=>tools.app.act(async()=>{
    await apply(null);panel.close();
  }));
  clear.disabled=!color;
  source.onclick=event=>{
    const r=source.getBoundingClientRect();
    if(!source.naturalWidth||!r.width||!r.height)return;
    const x=Math.floor((event.clientX-r.left)*source.naturalWidth/r.width);
    const y=Math.floor((event.clientY-r.top)*source.naturalHeight/r.height);
    if(x<0||y<0||x>=source.naturalWidth||y>=source.naturalHeight)return;
    const sample=element('canvas');sample.width=sample.height=1;
    const ctx=sample.getContext('2d');
    if(!ctx)return;
    ctx.drawImage(source,x,y,1,1,0,0,1,1);
    const pixel=ctx.getImageData(0,0,1,1).data;
    if(!pixel[3]){
      panel.status.textContent=t('该像素已透明，请选择其他颜色','Already transparent. Pick another pixel.');
      return;
    }
    picker.value='#'+Array.from(pixel.slice(0,3)).map(v=>v.toString(16).padStart(2,'0')).join('');
    panel.status.textContent=picker.value.toUpperCase();
  };
  panel.body.append(source,field(t('透明色','Transparent color'),picker),clear);
  panel.status.textContent=source.alt;panel.open();
}

const schemes=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6'];
export function pictureColors(tools:OfficeTools,drawing:Fields,grid:()=>HTMLElement|undefined,theme:Fields,
  disabled:boolean,apply:(value:Fields)=>Promise<unknown>){
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const edit=(v:Fields)=>tools.app.act(async()=>{await apply(v)});
  const settings=object(object(drawing.tree).picture);
  const level=numeric(settings.brightness);
  const brightness=(n:number)=>edit({picture:{brightness:Math.round((level+n)*10)/10}});
  const tree=object(drawing.tree);
  const preview=picturePreview(grid,drawing);
  const change=(patch:Fields,display=patch)=>({disabled,preview:preview(display),run:()=>edit(patch)});
  const withBorder=(patch:Fields)=>tree.stroke?patch:{strokeTheme:'dk1',...patch};
  const border=(patch:Fields)=>change(withBorder(patch),{stroke:tree.stroke??'#000000',...patch});
  const borders:HTMLButtonElement=tools.menu(['图片边框','Picture border'],'square',[
    {label:t('无边框颜色','No border'),...change({stroke:'none'})},
    {label:t('自动','Automatic'),...change({strokeTheme:'dk1',lineWidth:1},{stroke:'#000000',lineWidth:1})},
    {label:t('主题颜色','Theme colors'),run:()=>{},children:records(theme.palette).flatMap(item=>{
      const scheme=schemes[Number(item.index)],hex=solidColor(item.color);
      return scheme&&hex?[{label:scheme+' · '+hex,swatch:hex,
        ...change({strokeTheme:scheme,lineWidth:tree.lineWidth??2},{stroke:hex,lineWidth:tree.lineWidth??2})}]:[];
    })},
    {label:t('标准色','Standard colors'),run:()=>{},children:standardColors.map(hex=>({
      label:'#'+hex,swatch:'#'+hex,...change({stroke:'#'+hex,lineWidth:tree.lineWidth??2})}))},
    {label:t('其他边框颜色…','More border colors…'),disabled,run:()=>tools.app.form(borders,[
      {id:'color',type:'color',label:t('颜色','Color'),value:stringValue(tree.stroke)||'#30689f'},
    ],v=>apply({stroke:v.color,lineWidth:tree.lineWidth??2}))},
    {label:t('粗细','Weight'),run:()=>{},children:[1,2,3,4,6].map(lineWidth=>({
      label:lineWidth+' px',checked:lineWidth===tree.lineWidth,...border({lineWidth})}))},
    {label:t('线型','Line style'),run:()=>{},children:([['solid','实线','Solid'],['dash','虚线','Dash'],['dot','点线','Dot']] as const).map(([dash,zh,en])=>({
      label:t(zh,en),checked:dash===(tree.dash??'solid'),...border({dash})}))},
  ]);
  return tools.group(['图片样式','Picture styles'],tools.menu(['色彩','Color'],'palette',[
    ...([['auto','自动','Automatic'],['grayscale','灰度','Grayscale'],['mono','黑白','Black and white'],['wash','冲蚀','Washout']] as const)
      .map(([mode,zh,en])=>({label:t(zh,en),disabled,checked:(settings.mode??'auto')===mode,
        run:()=>edit({picture:{mode}})})),
  ]),tools.rows([tools.action(['增加亮度','Increase brightness'],'sun',()=>brightness(.1),{compact:true,disabled:disabled||level>=1})],
    [tools.action(['降低亮度','Decrease brightness'],'moon',()=>brightness(-.1),{compact:true,disabled:disabled||level<=-1})]),
    tools.action(['设置透明色','Set transparent color'],'pipette',anchor=>{
      const item=grid()?.querySelector<HTMLImageElement>('[data-drawing-id="'+CSS.escape(stringValue(drawing.id))+'"] img');
      if(item?.naturalWidth)transparentColor(tools,anchor,item,stringValue(settings.transparent),transparent=>apply({picture:{transparent}}));
    },{disabled}),borders,effectMenu(tools,false,disabled,edit,true,preview),
    tools.action(['重设图片样式','Reset picture style'],'rotate-ccw',()=>edit({resetBorder:true,effect:{kind:'clear'},rotation3d:'none',
      picture:{mode:'auto',transparent:null,brightness:0}}),{disabled}));
}
