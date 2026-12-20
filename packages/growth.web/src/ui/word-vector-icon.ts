import { maxSvgBytes, staticSvgSource, staticSvgElement, staticSvgAttribute } from '@mokrew/document/docx/static-svg';
import { rasterizeOfficeSvg } from './office-svg-file.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

import { element } from './dom.js';
import { object, solidColor, stringValue } from './office-ribbon.js';
import { themeColors } from './word-color-picker.js';

// The exact same local path is used for the gallery sample and the saved SVG.
const library: Array<[Caption,Array<[string,Caption,string]>]> = [
  [['状态','Status'],[
    ['checked',['勾选','Checked'],'M20 10A8.5 8.5 0 1 1 15 4M8 11l4 4 9-10'],
    ['warning',['警告','Warning'],'M12 3 2 20H22ZM12 9v4m0 3v.5'],
  ]],
  [['行程','Schedule'],[
    ['location',['位置','Location'],'M12 22Q5 14 5 9a7 7 0 0 1 14 0Q19 14 12 22ZM15 9a3 3 0 1 1-6 0 3 3 0 1 1 6 0'],
    ['calendar',['日历','Calendar'],'M4 5h16v16H4ZM8 3v4m8-4v4M4 10h16m-7 4h3v3h-3Z'],
  ]],
  [['设备','Equipment'],[
    ['gauge',['仪表','Gauge'],'M3 16a9 9 0 1 1 18 0l-2 3H5ZM12 15l4-6M6 12l1 1m3-6v1m8 4-1 1'],
    ['camera',['相机','Camera'],'M2 7h5l2-3h6l2 3h5v13H2ZM16 13a4 4 0 1 1-8 0 4 4 0 1 1 8 0M19 10h.25'],
  ]],
  [['办公','Office'],[
    ['safety',['安全','Safety'],'M4 6l8-4 8 4v5q0 6-8 11-8-5-8-11ZM8 11l3 3 5-6'],
    ['document',['文档','Document'],'M5 2h9l5 5v15H5ZM14 2v6h5M9 12h6m-6 4h4'],
  ]],
];
const pickFile: Caption = ['从 SVG 文件插入', 'Insert from SVG file'];

// Validate before Image.decode or preview creation. Never add parsed nodes to the live document.
function validateWordSvg(view:OfficeView,base64:string) {
  const error=()=>new Error(view.tools.label(['仅可使用不含外部引用或脚本的静态 SVG。','Choose a static SVG with only local references.']));
  if (base64.length>Math.ceil(maxSvgBytes/3)*4)
    throw new Error(view.tools.label(['矢量图标不能超过 2 MiB','SVG icons must be at most 2 MiB']));
  const bytes=Uint8Array.from(atob(base64),c=>c.charCodeAt(0));
  const source=new TextDecoder('utf-8',{fatal:true}).decode(bytes);
  if (bytes.length>maxSvgBytes || !staticSvgSource(source)) throw error();
  const root=new DOMParser().parseFromString(source,'image/svg+xml').documentElement;
  let count=0;
  function validate(node:Element,depth:number):void {
    if (depth>64 || ++count>8000 || !staticSvgElement(node.namespaceURI,node.localName)) throw error();
    for(const attr of node.attributes)
      if (!staticSvgAttribute(attr.namespaceURI,attr.localName,attr.value)) throw error();
    for(const child of node.children) validate(child,depth+1);
  }
  if (root.localName!=='svg') throw error();
  validate(root,1);
  return root;
}

export async function rasterizeWordSvg(view:OfficeView,base64:string) {
  validateWordSvg(view,base64);
  return rasterizeOfficeSvg(base64);
}

function recolor(root:Element,color:string) {
  // Recolour the fill, leaving borders and highlights intact. Line icons
  // have no solid fill. Preserve local references and transparent regions.
  for(const attr of ['stop-color','fill','stroke']) {
    const painted=[root,...root.querySelectorAll('['+attr+']')].filter(node=>
      /^#[0-9a-f]{3}(?:[0-9a-f]{3})?$/iu.test(node.getAttribute(attr)??''));
    if(!painted.length)continue;
    for(const node of painted)node.setAttribute(attr,color);
    const bytes=new TextEncoder().encode(new XMLSerializer().serializeToString(root));
    let binary='';
    for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
    return btoa(binary);
  }
}

export function wordVectorColor(view:OfficeView,picture:Fields,palette:Fields,readOnly:boolean) {
  const resource=stringValue(picture.vectorResourceId),drawingId=stringValue(picture.drawingId);
  const read=view.readWordVector;
  if(!resource||!read)return;
  const selected=object(object(picture.pictureSources).vectorTheme);
  const options=themeColors.filter(([key])=>solidColor(palette[key])).map(([key,,caption])=>[key,caption] as const);
  return view.tools.form(['图标颜色','Icon color'],'paint-bucket',[
    {id:'theme',label:['主题色','Theme color'],value:stringValue(selected.name)||'custom',
      options:[['custom',['自定义','Custom']],...options]},
    {id:'color',type:'color',label:['自定义颜色','Custom color'],value:solidColor(selected.color)||'#206680',
      enabledWhen:{id:'theme',value:'custom'}},
  ],readOnly?undefined:async values=>{
    const name=values.theme??'custom',color=solidColor(name==='custom'?values.color:palette[name]);
    const {base64,valid}=await read(drawingId,resource);
    const svgBase64=color&&recolor(validateWordSvg(view,base64),color);
    if(!svgBase64)throw new Error(view.tools.label(['此图标没有可修改的直接颜色','No editable explicit color in this icon']));
    const {pngBase64}=await rasterizeWordSvg(view,svgBase64);
    if(!valid())throw new Error(view.tools.label(['请重新选择矢量图标','Select the vector icon again']));
    return {kind:'word.replaceImage',drawingId,fileName:resource.split('/').pop(),mimeType:'image/png',svgBase64,base64:pngBase64,
      ...(name==='custom'?{}:{vectorTheme:{name,color}})};
  });
}

export function wordVectorIconTool(view: OfficeView, target: Fields, editable: boolean): HTMLButtonElement {
  const tools = view.tools;
  const insert = async (fileName: string, alt: string, svgBase64: string, limit: number) => {
    const { width, height, pngBase64 } = await rasterizeWordSvg(view,svgBase64);
    const scale = limit / Math.max(width, height);
    await tools.dispatch({ kind: 'word.insertImage', ...target, fileName, alt, svgBase64, mimeType: 'image/png',
      base64: pngBase64, width: width * scale, height: height * scale });
  };
  return tools.action(['矢量图标', 'Vector icon'], 'shapes', anchor => {
    tools.app.popups.menu(anchor.getBoundingClientRect(), [
      ...library.flatMap(([category,items],i)=>[
        {label:tools.label(category),disabled:true,separated:i>0,run:()=>{}},
        ...items.map(([name,caption,path])=>{
          const svgBase64=btoa('<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24">'+
            '<path d="'+path+'" fill="none" stroke="#206680" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>');
          return {label:tools.label(caption),leadingSample:()=>{
            const sample=element('img');
            sample.alt='';sample.src='data:image/svg+xml;base64,'+svgBase64;
            return sample;
          },run:()=>tools.app.act(()=>insert(name+'.svg',tools.label(caption),svgBase64,42))};
        }),
      ]),
      { label: tools.label(pickFile), icon: 'file-image', separated: true,
        run: () => view.file(pickFile, anchor, ['svg'], data => insert(data.name, data.name, data.base64, 96)) },
    ]);
  }, { disabled: !editable });
}
