import {button,element} from './dom.js';
import {object,solidColor,type Fields} from './office-ribbon.js';
import type {OfficeView} from './office-workbench.js';
import {openWordSettings,opt} from './word-settings.js';
import {wordSplitButton} from './word-split-button.js';

const picture=['图片背景…','Picture background…'] as const;
const gradient=['自定义渐变…','Custom gradient…'] as const;
const tile=['平铺','Tile'] as const;
const stretch=['拉伸','Stretch'] as const;

export function wordBackgroundCommands(view:OfficeView, word:Fields, anchor:HTMLElement, watermark:(anchor:HTMLElement)=>void) {
  const {tools}=view;
  const root=element('div','word-background-commands');
  const drawing=word.documentFamily!=='strict';
  const close=()=>tools.app.popups.close();
  const fill=solidColor(word.pageBackground)||'#ffffff';
  const choosePicture=(initial:string)=>{
    close();
    view.file(picture,anchor,['png','jpeg','jpg','gif'],async file=>{
      const photo=new Image();
      photo.alt=file.name;
      photo.src='data:'+file.mime+';base64,'+file.base64;
      await photo.decode();
      openWordSettings(tools,anchor,picture,[{name:picture,fields:[
        {key:'backgroundMode',title:['填充方式','Fill mode'],value:initial,options:[['tile',tile],['frame',stretch]]},
      ]}],d=>({kind:'word.setPageBackground',color:fill,image:{
        fileName:file.name,base64:file.base64,mimeType:file.mime,tile:d.backgroundMode==='tile',
      }}),(preview,d)=>{
        const box=element('span','word-background-sample');
        box.style.backgroundImage='url("'+photo.src+'")';
        box.style.backgroundSize=d.backgroundMode==='tile'?'40% auto':'100% 100%';
        preview.replaceChildren(box,element('span','',file.name));
      });
    });
  };
  const chooseGradient=()=>{
    close();
    const old=object(word.pageBackgroundGradient);
    openWordSettings(tools,anchor,gradient,[{name:gradient,fields:[
      {key:'start',title:['起始颜色','Start color'],type:'color',value:fill},
      {key:'end',title:['结束颜色','End color'],type:'color',value:solidColor(old.endColor)||'#a8cbea'},
      {key:'angle',title:['角度','Angle'],value:old.angle??45,options:opt(['0','0°','0°'],['45','45°','45°'],['90','90°','90°'],['135','135°','135°'])},
    ]}],d=>({kind:'word.setPageBackground',color:d.start,image:null,gradient:{angle:Number(d.angle),endColor:d.end}}),
    (preview,d)=>{
      const box=element('span','word-background-sample');
      box.style.background='linear-gradient('+(180-Number(d.angle))+'deg,'+d.start+','+d.end+')';
      preview.replaceChildren(box);
    });
  };
  if(drawing){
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
