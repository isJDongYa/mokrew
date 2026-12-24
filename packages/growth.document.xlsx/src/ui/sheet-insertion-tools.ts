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
import type { SheetTools, SheetWorkbench, SheetSelection } from './sheet-workbench.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { localPanel } from './sheet-local-panels.js';
import { splitTool } from './sheet-style-actions.js';
import { sheetSymbols } from './sheet-tool-controls.js';
import { attachmentThumbnail } from '@mokrew/document/ui/office-attachment-thumbnail';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';

type Selection=()=>SheetSelection|undefined;
const artwork=[
  ['箭头与方向','Arrows and directions','← 左箭头 Left','↑ 上箭头 Up','→ 右箭头 Right','↓ 下箭头 Down','↔ 双向箭头 Both','↗ 右上箭头 Northeast','↺ 逆时针 Counterclockwise','↻ 顺时针 Clockwise'],
  ['字母','Letters','Ⓐ 字母A A','Ⓑ 字母B B','Ⓒ 字母C C','Ⓓ 字母D D','α 阿尔法 Alpha','β 贝塔 Beta','γ 伽马 Gamma','Ω 欧米伽 Omega'],
  ['公式符号','Formula symbols','＋ 加 Plus','− 减 Minus','× 乘 Times','÷ 除 Divide','± 正负 Plus-minus','∑ 求和 Sum','∞ 无穷 Infinity','√ 平方根 Square-root'],
  ['基础形状','Basic shapes','● 圆形 Circle','■ 方形 Square','◆ 菱形 Diamond','▲ 三角形 Triangle','★ 五角星 Star','♥ 心形 Heart','⬟ 五边形 Pentagon','⬢ 六边形 Hexagon'],
  ['动植物','Animals and plants','🐟 鱼 Fish','🐦 鸟 Bird','🐢 乌龟 Turtle','🐱 猫 Cat','🐶 狗 Dog','🌲 树 Tree','🌱 幼苗 Seedling','🌻 向日葵 Sunflower'],
] as const;

export function worksheetIcons(tools:SheetTools,selected:Selection,disabled:boolean) {
  const title=tools.label(['图标','Icons']);
  return tools.action(['图标','Icons'],'shapes',anchor=>{
    const at=selected();
    if(!at)return;
    const panel=element('div','menu sheet-icon-gallery');
    panel.setAttribute('role','dialog');
    panel.ariaLabel=title;
    const query=input(tools.label(['搜索图标','Search icons']),'','search');
    query.ariaLabel=query.placeholder;
    const results=element('div','sheet-icon-results');
    const refresh=()=>{
      results.replaceChildren();
      const needle=query.value.trim().toLocaleLowerCase();
      for(const [zh,en,...icons] of artwork){
        const section=element('section');
        const caption=tools.label([zh,en]);
        const grid=element('div','sheet-icon-grid');
        for(const entry of icons){
          if(![zh,en,entry].join(' ').toLocaleLowerCase().includes(needle))continue;
          const [glyph,name,english]=entry.split(' ');
          if(!glyph||!name||!english)continue;
          const label=tools.label([name,english]);
          const canvas=element('canvas');
          canvas.width=canvas.height=192;
          const brush=canvas.getContext('2d');
          if(!brush)continue;
          brush.font='128px system-ui,"Apple Color Emoji","Segoe UI Emoji",sans-serif';
          brush.fillStyle='#286497';brush.textBaseline='middle';brush.textAlign='center';
          brush.fillText(glyph,96,96,176);
          const choice=button(label,()=>{
            tools.app.popups.close();
            tools.app.act(()=>tools.dispatch({kind:'sheet.addImage',sheetId:at.sheet,
              name:label,mimeType:'image/png',alt:label,dataBase64:canvas.toDataURL('image/png').split(',')[1],
              anchor:{kind:'oneCell',from:{column:at.column,row:at.row,columnOffset:0,rowOffset:0},width:64,height:64}}));
          },undefined,'flat-button');
          choice.title=label;choice.replaceChildren(canvas);
          grid.append(choice);
        }
        if(grid.childElementCount){section.append(element('strong','',caption),grid);results.append(section)}
      }
      if(!results.childElementCount)results.append(element('p','muted',tools.label(['没有匹配的图标','No matching icons'])));
    };
    query.oninput=refresh;refresh();
    panel.append(query,results);tools.app.popups.open(anchor.getBoundingClientRect(),panel);
    query.focus();
  },{disabled});
}

export function localFileTools(view:SheetWorkbench,selected:Selection,disabled:boolean) {
  const {tools}=view;
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const attach=(anchor:HTMLElement,mode:'document'|'attachment'|'object')=>{
    const at=selected();
    if(!at)return;
    const asDocument=mode==='document';
    const title=asDocument?label('插入文档','Insert document'):mode==='object'?label('插入对象','Insert object'):label('插入附件','Insert attachment');
    const choose=()=>view.file(asDocument?['选择本地文档','Choose a local document']:[title,title],anchor,
      asDocument?['docx','xlsx','pptx','pdf','doc','xls','ppt','txt','csv']:[],data=>
        tools.dispatch({kind:'sheet.addFileAttachment',sheetId:at.sheet,cell:at.cell,fileName:data.name,
          dataBase64:data.base64,previewBase64:attachmentThumbnail(data.name)}));
    if(mode==='attachment')return choose();
    const p=localPanel(tools,anchor,title,label('浏览本地文件','Browse local files'),async()=>{p.close();choose()});
    p.body.append(element('strong','',label('本地位置','Local files')),
      element('p','',asDocument?label('选择办公文档、PDF、文本或 CSV，在 '+at.cell+' 嵌入副本并显示文件图标。',
        'Embed a copy of a document, PDF, text or CSV at '+at.cell+' with a file icon.'):
        label('从本地文件创建嵌入对象，以图标显示。','Create an embedded object from a local file and display it as an icon.')));
    p.open();
  };
  const documentTool=tools.action(['插入文档','Insert document'],'file-input',a=>attach(a,'document'),{disabled});
  const main=tools.action(['插入附件','Insert attachment'],'paperclip',a=>attach(a,'attachment'),{disabled});
  const more=tools.action(['附件选项','Attachment options'],'chevron-down',a=>{
    tools.app.popups.menu(a.getBoundingClientRect(),[
      {label:label('附件','Attachment'),icon:'paperclip',run:()=>attach(main,'attachment')},
      {label:label('对象','Object'),icon:'file-input',run:()=>attach(main,'object')},
      {label:label('签名','Signature'),icon:'pen-line',run:()=>{},children:[
        {label:label('插入手写签名图片','Insert signature image'),run:()=>{
          const at=selected();if(!at)return;
          view.file(['选择签名图片','Choose a signature image'],main,['png','jpg','jpeg'],data=>
            tools.dispatch({kind:'sheet.addImage',sheetId:at.sheet,name:data.name,alt:label('手写签名图片','Signature image'),
              mimeType:data.mime,dataBase64:data.base64,anchor:{kind:'oneCell',from:{column:at.column,row:at.row,columnOffset:0,rowOffset:0},width:180,height:60}}));
        }},
      ]},
    ]);
  },{compact:true,disabled});
  more.setAttribute('aria-haspopup','menu');
  return {documentTool,attachment:splitTool(main,more)};
}

export function sparklineTool(tools:SheetTools,selected:Selection,types:readonly (readonly ['line'|'column'|'stacked', OfficeOption[1]])[],disabled:boolean){
  const open=(anchor:HTMLElement,type:'line'|'column'|'stacked')=>{
    const at=selected();if(!at)return;
    const position=tools.label(['放置区域','Location range']);
    tools.app.form(anchor.getBoundingClientRect(),[
      {id:'source',label:tools.label(['数据区域','Data range']),value:at.range},
      {id:'destination',label:position,value:''},
    ],values=>tools.dispatch({kind:'sheet.insertSparkline',sheetId:at.sheet,type,source:values.source??at.range,destination:values.destination??''}),undefined,
    form=>{
      form.dataset.sparklineType=type;
      queueMicrotask(()=>form.querySelectorAll('input')[1]?.focus());
      return undefined;
    },{label:tools.label(['创建迷你图','Create sparkline'])});
  };
  const main=tools.action(['插入迷你图','Insert sparkline'],'chart-no-axes-column',a=>open(a,'line'),{disabled});
  const arrow=tools.action(['迷你图类型','Sparkline type'],'chevron-down',a=>{
    tools.app.popups.menu(a.getBoundingClientRect(),types.map(([type,caption])=>({label:tools.label(caption),
      icon:type==='line'?'chart-line':type==='column'?'chart-column':'chart-no-axes-column',run:()=>open(main,type)})));
  },{compact:true,disabled});
  arrow.setAttribute('aria-haspopup','menu');
  return splitTool(main,arrow);
}

export function symbolTool(tools:SheetTools,font:string,insert:(value:string)=>void,disabled:boolean) {
  const main=tools.action(['符号','Symbol'],'omega',a=>sheetSymbols(tools.app,a,font,insert),{disabled});
  const arrow=tools.action(['常用符号','Common symbols'],'chevron-down',a=>{
    tools.app.popups.menu(a.getBoundingClientRect(),[
      ...['✓','○','●','★','±','×','÷','→','℃'].map(symbol=>({label:symbol,run:()=>insert(symbol)})),
      {label:tools.label(['其他符号','More symbols']),separated:true,run:()=>sheetSymbols(tools.app,main,font,insert)},
    ]);
  },{compact:true,disabled});
  arrow.setAttribute('aria-haspopup','menu');
  return splitTool(main,arrow);
}
