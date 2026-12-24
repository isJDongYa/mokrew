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
import { wordCanvasContext } from './word-dom.js';
import { wordMenuBranch } from './word-native-menu.js';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { itemAt, object, solidColor, type Fields } from '@mokrew/contracts/field-values';
import type { WordWorkbench } from './word-workbench.js';
import { openWordSettings, opt } from './word-settings.js';
import { wordSplitButton } from './word-split-button.js';

const picture=['图片背景…','Picture background…'] as const;
const gradient=['自定义渐变…','Custom gradient…'] as const;
const tile=['平铺','Tile'] as const;
const stretch=['拉伸','Stretch'] as const;

type BackgroundView = Pick<WordWorkbench,'tools'|'file'>;
function backgroundActions(view:BackgroundView,word:Fields,anchor:HTMLElement,restore?:()=>void) {
  const {tools}=view;
  const close=()=>tools.app.popups.close();
  const fill=solidColor(word.pageBackground)||'#ffffff';
  const choosePicture=(initial:string)=>{
    close();
    view.file(picture,anchor,['png','jpeg','jpg','gif'],async file=>{
      const mimeType=file.mime;
    if(mimeType!=='image/png' && mimeType!=='image/jpeg' && mimeType!=='image/gif') {
      throw new Error(tools.label(['不支持的图片格式', 'Unsupported picture format']));
    }
    const photo=new Image();
      photo.alt=file.name;
      photo.src='data:'+file.mime+';base64,'+file.base64;
      await photo.decode();
      openWordSettings(tools,anchor,picture,[{name:picture,fields:[
        {key:'backgroundMode',title:['填充方式','Fill mode'],value:initial,options:[['tile',tile],['frame',stretch]]},
      ]}],d=>({kind:'word.setPageBackground' as const,color:fill,image:{
        fileName:file.name,base64:file.base64,mimeType,tile:d.backgroundMode==='tile',
      }}),(preview,d)=>{
        const box=element('span','word-background-sample');
        box.style.backgroundImage='url("'+photo.src+'")';
        box.style.backgroundSize=d.backgroundMode==='tile'?'40% auto':'100% 100%';
        const caption=element('div','word-background-caption');
        caption.append(element('div','',file.name),element('span','muted',tools.label([
          '应用于整篇文稿。勾选“打印背景”后才会打印图片。',
          'Applies to the whole document. Enable Print background to print the picture.'])));
        preview.replaceChildren(box,caption);
      },restore);
    });
  };
  const chooseGradient=()=>{
    close();
    const old=object(word.pageBackgroundGradient);
    openWordSettings(tools,anchor,gradient,[{name:gradient,fields:[
      {key:'start',title:['起始颜色','Start color'],type:'color',value:fill},
      {key:'end',title:['结束颜色','End color'],type:'color',value:solidColor(old.endColor)||'#a8cbea'},
      {key:'angle',title:['角度','Angle'],value:old.angle??45,options:opt(['0','0°','0°'],['45','45°','45°'],['90','90°','90°'],['135','135°','135°'])},
    ]}],d=>({kind:'word.setPageBackground' as const,color:d.start??fill,image:null,gradient:{angle:Number(d.angle),endColor:d.end??'#a8cbea'}}),
    (preview,d)=>{
      const box=element('span','word-background-sample');
      box.style.background='linear-gradient('+(180-Number(d.angle))+'deg,'+d.start+','+d.end+')';
      preview.replaceChildren(box);
    });
  };
  return {choosePicture,chooseGradient};
}

export function wordBackgroundChoice(view:BackgroundView,word:Fields,anchor:HTMLElement,restore:()=>void):MenuAction {
  const {tools}=view;
  const {choosePicture}=backgroundActions(view,word,anchor,restore);
  return {label:tools.label(['更换背景','Change background']),icon:'paint-bucket',hoverOpen:true,run:()=>{},
    children:[{label:tools.label(['本地图片','Local picture']),icon:'image',
      sample:()=>element('small','muted',tools.label(['整篇文稿','Whole document'])),
      run:()=>choosePicture(object(word.pageBackgroundImage).tile?'tile':'frame')}]};
}

export function wordBackgroundCommands(view:WordWorkbench, word:Fields, anchor:HTMLElement, watermark:(anchor:HTMLElement)=>void) {
  const {tools}=view;
  const root=element('div','word-background-commands');
  const {choosePicture,chooseGradient}=backgroundActions(view,word,anchor);
  const close=()=>tools.app.popups.close();
  if(word.documentFamily!=='strict'){
    const controls=element('div','word-background-modes');
    const main=button(tools.label(picture),()=>choosePicture(object(word.pageBackgroundImage).tile?'tile':'frame'));
    const arrow=button(tools.label(['图片背景选项','Picture background options']),()=>{
      controls.hidden=!controls.hidden;
      arrow.setAttribute('aria-expanded',String(!controls.hidden));
      if(!controls.hidden)controls.scrollIntoView({block:'nearest'});
    },'chevron-down');
    controls.hidden=true;
    controls.append(button(tools.label(tile),()=>choosePicture('tile')),button(tools.label(stretch),()=>choosePicture('frame')));
    const other=element('details','word-background-other');
    other.append(element('summary','',tools.label(['其他背景','Other backgrounds'])),
      button(tools.label(gradient),chooseGradient),button(tools.label(['平铺图片…','Tile picture…']),()=>choosePicture('tile')),
      button(tools.label(['拉伸图片…','Stretch picture…']),()=>choosePicture('frame')));
    other.addEventListener('toggle',()=>{if(other.open)other.scrollIntoView({block:'nearest'})});
    root.append(wordSplitButton(main,arrow,'word-background-split'),controls,other);
  }
  root.append(button(tools.label(['水印','Watermark']),()=>{close();watermark(anchor)}));
  return root;
}

// A texture or motif is stored as a self-contained repeating image, so it
// follows the same document relationships as a user-supplied tiled picture.
function backgroundTile(texture:boolean,kind:string,paper:string,ink:string,scale:number) {
  const tile=document.createElement('canvas');
  tile.width=tile.height=Math.max(4,Math.round((texture?40:12)*scale/100));
  const g=wordCanvasContext(tile),n=tile.width;
  g.fillStyle=paper;g.fillRect(0,0,n,n);
  g.strokeStyle=ink;g.fillStyle=ink;
  if(texture){
    for(let i=0;i<n;i++){
      g.globalAlpha=kind==='weave'?.08*(i%3):.03*(2+Math.cos(i*6*Math.PI/n));
      g.fillRect(0,i,n,1);
      if(kind==='weave')g.fillRect(i,0,1,n);
    }
  }else if(kind==='dots'){
    g.beginPath();g.arc(n/2,n/2,n/8,0,Math.PI*2);g.fill();
  }else if(kind==='grid'){
    g.fillRect(0,0,1,n);g.fillRect(0,0,n,1);
  }else{
    g.beginPath();g.moveTo(0,n);g.lineTo(n,0);g.stroke();
  }
  return tile.toDataURL('image/png');
}

export function wordBackgroundMenu(view:WordWorkbench,word:Fields,owner:HTMLButtonElement){
  const {tools}=view;
  const {choosePicture,chooseGradient}=backgroundActions(view,word,owner);
  const group=tools.label(['背景','Background']);
  const format=tools.label(['格式','Format']);
  const disabled=word.documentFamily==='strict';
  const solid=(color:string)=>({kind:'word.setPageBackground' as const,color,image:null});
  const open=(kind:'solid'|'pattern'|'texture')=>{
    const texture=kind==='texture';
    const title=texture?['纹理','Texture'] as const:kind==='pattern'?['图案','Pattern'] as const:['其他填充颜色','More fill colors'] as const;
    const make=(d:Record<string,string>)=>backgroundTile(texture,d.tile ?? (texture?'weave':'lines'),d.color ?? '#FFFFFF',d.ink ?? (texture?'#A48C69':'#C3D5EA'),Number(d.scale));
    openWordSettings(tools,owner,title,[{name:title,fields:[
      {key:'color',title:['背景色','Background color'],type:'color',value:solidColor(word.pageBackground)||'#FFFFFF'},
      ...(kind==='solid'?[]:[
        {key:'tile',title,value:texture?'weave':'lines',options:texture?
          opt(['weave','织物','Woven'],['paper','纸纹','Paper']):opt(['lines','斜线','Diagonal'],['grid','网格','Grid'],['dots','圆点','Dots'])},
        {key:'ink',title:['前景色','Foreground color'] as const,type:'color' as const,value:texture?'#A48C69':'#C3D5EA'},
        {key:'scale',title:['缩放','Scale'] as const,value:'100',options:opt(['50','50%','50%'],['100','100%','100%'],['200','200%','200%'])},
      ]),
    ]}],d=>kind==='solid'?solid(d.color ?? '#FFFFFF'):{...solid(d.color ?? '#FFFFFF'),image:{
      fileName:'paper-'+d.tile+'.png',base64:itemAt(make(d).split(','),1),mimeType:'image/png',tile:true,
    }},(node,d)=>{
      const swatch=element('span','word-background-sample');
      swatch.style.backgroundColor=d.color ?? '#FFFFFF';
      if(kind!=='solid')swatch.style.backgroundImage='url("'+make(d)+'")';
      node.replaceChildren(swatch);
    });
  };
  wordMenuBranch(owner,(section,activate)=>[
    {section,group:tools.label(['页面背景','Page background']),label:group,run:()=>activate(owner)},
    {section:format,group,label:tools.label(['其他填充颜色…','More fill colors…']),run:()=>open('solid')},
    {section:format,group,label:tools.label(['取色器','Eyedropper']),disabled:!view.pickWordColor,
      run:()=>view.pickWordColor?.(color=>tools.app.act(()=>tools.dispatch(solid(color))))},
    {section:format,group,label:tools.label(['渐变…','Gradient…']),disabled,run:chooseGradient},
    {section:format,group,label:tools.label(['纹理…','Texture…']),disabled,run:()=>open('texture')},
    {section:format,group,label:tools.label(['图案…','Pattern…']),disabled,run:()=>open('pattern')},
    {section:format,group,label:tools.label(['图片…','Picture…']),disabled,run:()=>choosePicture('frame')},
  ]);
}
