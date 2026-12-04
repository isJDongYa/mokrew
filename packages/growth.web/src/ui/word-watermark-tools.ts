import { records } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const pictureTypes = ['png','jpeg','jpg','gif'];
const textLabel = ['文字水印','Text watermark'] as const;
const imageLabel = ['图片水印','Picture watermark'] as const;
const all = ['整个文档','Entire document'] as const;
const current = ['当前节','Current section'] as const;

export function wordWatermarkTools(view: OfficeView, section: Fields | undefined, id: string, editable: boolean): HTMLElement[] {
  const tools = view.tools;
  const canRemove = editable && id && records(section?.headers).some(item=>records(item.watermarks).length);
  const pickPicture = (anchor: HTMLElement, scope?: string) => view.file(imageLabel, anchor, pictureTypes, async file => {
    const sample = new Image();
    sample.src = 'data:' + file.mime + ';base64,' + file.base64;
    await sample.decode();
    const scale = Math.min(.75,300/sample.naturalWidth,240/sample.naturalHeight);
    await tools.dispatch({kind:'word.setSectionWatermark',watermark:'picture', ...(scope ? {sectionId:scope} : {}),
      fileName:file.name,mimeType:file.mime,base64:file.base64,opacity:28,
      width:sample.naturalWidth*scale,height:sample.naturalHeight*scale});
  });
  const picture = tools.action(imageLabel,'image',anchor => tools.app.popups.menu(anchor,
    ([[undefined,all],[id,current]] as const).filter(([scope])=>scope !== '').map(([scope, label])=>({
      label:tools.label(label),run:()=>pickPicture(anchor,scope),
    }))),{disabled:!editable});
  return [
    tools.form(textLabel,'type',[
      {id:'text',label:['水印文字','Watermark text'],value:''},
      {id:'color',label:['水印颜色','Watermark color'],type:'color',value:'#526578'},
      {id:'opacity',label:['不透明度（%）','Opacity (%)'],type:'number',value:'28'},
      {id:'rotation',label:['旋转角度（°）','Rotation (°)'],type:'number',value:'-35'},
      {id:'scope',label:['应用范围','Apply to'],value:'entire',options:[['entire',all],...(id ? [['section',current] as const] : [])]},
    ],editable ? values=>({
      kind:'word.setSectionWatermark',watermark:'text',text:values.text,color:values.color,
      opacity:Number(values.opacity),rotation:Number(values.rotation),...(values.scope==='section' && id ? {sectionId:id} : {}),
    }) : undefined),
    picture,
    tools.command(['移除本节水印','Remove section watermark'],'eraser',canRemove
      ? {kind:'word.setSectionWatermark',sectionId:id,watermark:'remove'} : undefined),
  ];
}
