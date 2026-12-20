import { drawingTextWarpPaths } from '@mokrew/document/drawing/shape-geometry-core';
import { glyphDefaults,wordArtEffects,wordArtPresets } from '@mokrew/document/docx/word-art';
import { element,input } from './dom.js';
import { object, numeric, records, stringValue } from './office-ribbon.js';
import type { Caption,Fields, OfficeField,OfficeOption, OfficeTab,OfficeTools } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';
import { wordSplitButton } from './word-split-button.js';

const transforms:Record<typeof wordArtPresets[number],Caption>={
  textArchUp:['上弧','Arch up'],textArchDown:['下弧','Arch down'],textWave1:['波浪','Wave'],
};
const presets:readonly OfficeOption[]=wordArtPresets.map(key=>[key,transforms[key]]);
const swatches:readonly OfficeOption[]=[
  ['#155982',['深蓝','Ocean blue']],['#b43342',['红色','Red']],['#187168',['青绿','Teal']],
  ['#74479d',['紫色','Purple']],['#ad6313',['金色','Gold']],
];
export function wordTextEffects(paint:(label:Caption,format:Fields)=>ReturnType<OfficeTools['item']>,tools:OfficeTools,disabled:boolean) {
  const branch=(title:Caption,children:ReturnType<typeof paint>[])=>({
    label:tools.label(title),children,disabled,hoverOpen:true,run:()=>{},
  });
  const {glyphGlow,glyphReflection,glyphShadow}=glyphDefaults;
  return [
    branch(['艺术字','WordArt'],swatches.map(([color,label],i)=>{
      const effect=['outlineShadow','reflection','shadow','outline','glow'][i]!;
      return paint(label,{glyphShadow:false,glyphGlow:false,glyphReflection:false,glyphDepth:false,
        glyphOutline:null,glyphFill:color,...wordArtEffects(effect,color)});
    })),
    branch(['阴影','Shadow'],[
      paint(['无阴影','No shadow'],{glyphShadow:false}),
      paint(['右下阴影','Bottom right'],{glyphShadow}),
      paint(['左下阴影','Bottom left'],{glyphShadow:{...glyphShadow,direction:135}}),
      paint(['向右偏移','Offset right'],{glyphShadow:{...glyphShadow,direction:0,distance:4,blur:1}}),
      paint(['向上偏移','Offset top'],{glyphShadow:{...glyphShadow,direction:270,distance:3,blur:1}}),
    ]),
    branch(['倒影','Reflection'],[
      paint(['无倒影','No reflection'],{glyphReflection:false}),
      paint(['紧密倒影','Tight reflection'],{glyphReflection}),
      paint(['半倒影','Half reflection'],{glyphReflection:{...glyphReflection,distance:2,extent:.5}}),
      paint(['完整倒影','Full reflection'],{glyphReflection:{...glyphReflection,distance:4,extent:1}}),
    ]),
    branch(['发光','Glow'],[
      paint(['无发光','No glow'],{glyphGlow:false}),
      ...swatches.slice(0,4).flatMap(([color,label])=>[3,7].map(radius=>paint(
        [label[0]+' '+radius+' 磅',label[1]+' '+radius+' pt'],{glyphGlow:{...glyphGlow,color,radius}}))),
    ]),
  ];
}

const effects:readonly OfficeOption[]=[
  ['plain',['实色','Solid']],['outline',['空心描边','Outline only']],['reflection',['倒影','Reflection']],
  ['outlineShadow',['轮廓与阴影','Outline and shadow']],['shadow',['阴影','Shadow']],['glow',['发光','Glow']],
];
const insertFields:OfficeField[]=[
  {id:'text',label:['艺术字正文','WordArt text']},
  {id:'preset',label:['形态','Transform'],options:presets,value:presets[0]![0]},
  {id:'color',label:['文字颜色','Text color'],type:'color',value:swatches[0]![0]},
  {id:'effect',label:['文字效果','Text effects'],options:effects,value:'plain'},
];

function insertion(tools:OfficeTools,values:Record<string,string>){
  if(!values.text?.trim())throw new Error(tools.label(['请输入艺术字正文','Enter WordArt text']));
  const {text,preset,color,effect}=values;
  return {kind:'word.insertWordArt',text,preset,color,...(effect==='plain'?{}:{effect}),name:tools.label(['艺术字','WordArt'])};
}

function artPreview(tools:OfficeTools,source?:Fields){
  return (form:HTMLFormElement,read:()=>Record<string,string>)=>{
    form.classList.add('word-art-form');
    const preview=element('div','word-art-preview');
    preview.setAttribute('aria-label',tools.label(['变形预览','Transform preview']));
    form.insertBefore(preview,form.querySelector('button[type=submit]'));
    const update=()=>{
      const values=read(),color=values.color!;
      const effect=source?source:wordArtEffects(values.effect,color);
      const outline=object(source?.glyphOutline);
      const run={bold:true,fontFamily:'Arial',...effect,text:values.text||tools.label(['艺术字','WordArt']),color,
        ...(source?.glyphFill==='none' && outline.width?{glyphOutline:{...outline,color}}:{})};
      const art=renderWordArt({wordArtPreset:values.preset,paragraphs:[{runs:[run]}]},280,90);
      if(art)preview.replaceChildren(art);
      for(const button of form.querySelectorAll<HTMLButtonElement>('[data-art-effect]')){
        button.setAttribute('aria-pressed',String(button.dataset.artColor===color && button.dataset.artEffect===values.effect));
      }
    };
    if(!source){
      const color=form.querySelector<HTMLInputElement>('input[type=color]')!;
      const effect=form.querySelector<HTMLSelectElement>('select[aria-label="'+tools.label(['文字效果','Text effects'])+'"]')!;
      const gallery=element('div','word-art-presets');
      gallery.setAttribute('role','group');gallery.setAttribute('aria-label',tools.label(['艺术字预设','WordArt presets']));
      const search=input(tools.label(['搜索艺术字','Search WordArt']),'','search');
      search.placeholder=tools.label(['搜索本机预设','Search local presets']);
      const empty=element('div','word-art-empty',tools.label(['没有匹配的本机预设','No matching local presets']));
      empty.setAttribute('role','status');
      for(const [key,caption] of effects.slice(0,4)){
        for(const [hex,name] of swatches){
          const button=element('button','word-art-swatch','A');
          button.type='button';
          button.dataset.artColor=hex;button.dataset.artEffect=key;
          button.title=tools.label(name)+' · '+tools.label(caption);
          button.setAttribute('aria-label',button.title);
          button.style.setProperty('--art-color',hex);
          button.addEventListener('click',()=>{
            color.value=hex;effect.value=key;update();
            form.querySelector<HTMLInputElement>('input[type=text]')?.focus();
          });
          gallery.append(button);
        }
      }
      search.addEventListener('input',()=>{
        const query=search.value.trim().toLocaleLowerCase();
        for(const button of gallery.querySelectorAll('button'))button.hidden=!button.title.toLocaleLowerCase().includes(query);
        empty.hidden=!!gallery.querySelector('button:not([hidden])');
      });
      search.addEventListener('keydown',event=>{
        if(event.key==='Enter'){event.preventDefault();gallery.querySelector<HTMLButtonElement>('button:not([hidden])')?.focus()}
      });
      empty.hidden=true;
      form.insertBefore(gallery,preview);form.insertBefore(search,preview);form.insertBefore(empty,preview);
    }
    update();form.addEventListener('input',update);form.addEventListener('change',update);
    return undefined;
  };
}

export function wordInsertArtTool(view:OfficeView,disabled:boolean,afterParagraphId:string){
  const {tools}=view;
  const main=tools.primary(tools.form(['插入艺术字','Insert WordArt'],'type',insertFields,disabled?undefined:
    values=>({...insertion(tools,values),...(afterParagraphId?{afterParagraphId}:{})}),'position',artPreview(tools)));
  const arrow=tools.action(['艺术字预设','WordArt presets'],'chevron-down',()=>main.click(),{compact:true,disabled});
  return wordSplitButton(main,arrow);
}

export function wordPlaceArtTool(view:OfficeView,disabled:boolean,place:(vertical?:boolean,drawing?:Fields)=>void){
  const {tools}=view;
  return tools.action(['放置艺术字','Place WordArt'],'type',anchor=>{
    tools.app.form(anchor.getBoundingClientRect(),insertFields.map(field=>({...field,label:tools.label(field.label),
      options:field.options?.map(([value,label])=>({value,label:tools.label(label)}))})),
      values=>place(false,insertion(tools,values)),tools.label(['在页面上绘制','Draw on page']),artPreview(tools));
  },{disabled});
}

export function canEditWordArt(drawing:Fields|undefined,readOnly:boolean) {
  const box=object(drawing?.box);
  return !readOnly && !!stringValue(drawing?.drawingId) && !!box.wordArtPreset && box.simple===true;
}

export function wordArtRibbon(view: OfficeView, drawing: Fields, readOnly: boolean): OfficeTab {
  const { tools } = view;
  const box = object(drawing.box);
  const drawingId = stringValue(drawing.drawingId);
  const paragraph=records(box.paragraphs)[0];
  const value = stringValue(paragraph?.text);
  const preset=stringValue(box.wordArtPreset);
  const color=stringValue(records(paragraph?.runs)[0]?.color).toLowerCase() || '#125a7c';
  const tab = tools.tab('word-text-box', ['艺术字格式', 'WordArt format'],
    tools.group(['文本', 'Text'], tools.form(['编辑艺术字', 'Edit WordArt text'], 'square-pen',
      [{ id: 'text', label: ['艺术字正文', 'WordArt text'], value },
       { id: 'preset', label: ['形态','Transform'],options:presets,value:preset },
       { id: 'color', label: ['文字颜色','Text color'],type:'color',value:color }],
      canEditWordArt(drawing,readOnly)
        ? values => ({ kind: 'word.setTextBoxText', drawingId,text:values.text,
          ...(values.preset!==preset ? {preset:values.preset} : {}),
          ...(values.color!==color ? {color:values.color} : {}) }) : undefined,'position',artPreview(tools,records(paragraph?.runs)[0]))));
  return { ...tab, contextual: true };
}

function wordArtPath(preset: string, width: number, height: number): string | undefined {
  const left = width * 0.045, right = width - left, middle = width / 2;
  switch (preset) {
    case 'textArchUp': return 'M ' + left + ' ' + height * 0.79 + ' Q ' + middle + ' ' + height * -0.04 + ' ' + right + ' ' + height * 0.79;
    case 'textArchDown': return 'M ' + left + ' ' + height * 0.43 + ' Q ' + middle + ' ' + height * 1.18 + ' ' + right + ' ' + height * 0.43;
    case 'textWave1': return 'M ' + left + ' ' + height * 0.65 + ' C ' + width * 0.29 + ' ' + height * 0.04
      + ' ' + width * 0.70 + ' ' + height * 1.10 + ' ' + right + ' ' + height * 0.57;
    default: return drawingTextWarpPaths(preset,[],width,height)[0];
  }
}

export function renderWordArt(box: Fields, width: number, height: number): SVGSVGElement | undefined {
  const preset = stringValue(box.wordArtPreset);
  const pathData = wordArtPath(preset, width, height);
  const paragraphs = records(box.paragraphs);
  const runs = records(paragraphs[0]?.runs);
  if (!pathData || paragraphs.length !== 1 || runs.length !== 1) return;
  const run = runs[0]!;
  const value = stringValue(run.text);
  if (!value) return;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.classList.add('word-art-viewport');
  svg.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  svg.setAttribute('role', 'img');
  svg.setAttribute('aria-label', value);
  Object.assign(svg.style, { inlineSize: '100%', blockSize: '100%', display: 'block', overflow: 'visible', pointerEvents: 'none' });
  const path = document.createElementNS(ns, 'path');
  path.id = 'word-art-' + crypto.randomUUID();
  path.setAttribute('d', pathData);
  path.setAttribute('fill', 'none');
  path.setAttribute('aria-hidden', 'true');
  const words = document.createElementNS(ns, 'text');
  const source = document.createElementNS(ns, 'textPath');
  source.setAttribute('href', '#' + path.id);
  source.setAttribute('startOffset', '50%');
  source.textContent = value;
  const family = stringValue(run.fontFamily) || 'Arial';
  const size = Math.min(height * 0.33, numeric(run.fontSize) || 28);
  words.setAttribute('font-family', family);
  words.setAttribute('font-size', String(size));
  words.setAttribute('fill', run.glyphFill==='none'?'none':stringValue(run.glyphFill)||stringValue(run.color) || '#125a7c');
  words.setAttribute('font-weight', run.bold ? '700' : '400');
  words.setAttribute('font-style', run.italic ? 'italic' : 'normal');
  words.setAttribute('text-anchor', 'middle');
  const outline = object(run.glyphOutline);
  const shadow=object(run.shadowProperties ?? (run.glyphShadow ? glyphDefaults.glyphShadow:{}));
  if (outline.color && numeric(outline.width) > 0) {
    words.setAttribute('stroke', stringValue(outline.color));
    words.setAttribute('stroke-width', String(numeric(outline.width)));
    words.setAttribute('stroke-linejoin', 'round');
  }
  if (shadow.color) {
    const radians = numeric(shadow.direction) * Math.PI / 180;
    const distance = numeric(shadow.distance);
    const alpha = Math.round(255 * Math.min(1, Math.max(0, numeric(shadow.alpha))));
    const color = stringValue(shadow.color) + alpha.toString(16).padStart(2, '0');
    words.style.filter = 'drop-shadow(' + distance * Math.cos(radians) + 'px ' + distance * Math.sin(radians) +
      'px ' + numeric(shadow.blur) / 2 + 'px ' + color + ')';
  }
  if(run.glyphGlow) {
    const glow=object(run.glyphGlow===true?glyphDefaults.glyphGlow:run.glyphGlow);
    const color=stringValue(glow.color)+Math.round(255*numeric(glow.alpha)).toString(16).padStart(2,'0');
    words.style.filter+=' drop-shadow(0 0 '+numeric(glow.radius)/2+'px '+color+')';
  }
  const measure = document.createElement('canvas').getContext('2d');
  if (measure) {
    measure.font = (run.italic ? 'italic ' : '') + (run.bold ? 'bold ' : '') + size + 'px ' + JSON.stringify(family);
    if (measure.measureText(value).width > width * 0.82) {
      source.setAttribute('textLength', String(width * 0.82));
      source.setAttribute('lengthAdjust', 'spacingAndGlyphs');
    }
  }
  words.append(source);
  svg.append(path, words);
  if(run.glyphReflection)reflectWordArt(svg,words,width,height);
  return svg;
}

// Reference the painted text once. Mirroring the entire SVG would put
// the reflection outside the document's fixed-size text-box viewport.
function reflectWordArt(svg:SVGSVGElement,words:SVGTextElement,width:number,height:number) {
  const ns='http://www.w3.org/2000/svg';
  const uid=svg.querySelector('path')!.id;
  words.id=uid+'-text';
  const defs=document.createElementNS(ns,'defs');
  const fade=document.createElementNS(ns,'linearGradient');
  fade.id=uid+'-fade';
  fade.setAttribute('x1','0');fade.setAttribute('x2','0');fade.setAttribute('y1','0');fade.setAttribute('y2','1');
  for(const [offset,alpha] of [['0.25','0'],['1','0.5']] as const){
    const stop=document.createElementNS(ns,'stop');
    stop.setAttribute('offset',offset);stop.setAttribute('stop-color','white');stop.setAttribute('stop-opacity',alpha);
    fade.append(stop);
  }
  const mask=document.createElementNS(ns,'mask');
  mask.id=uid+'-mask';mask.setAttribute('maskContentUnits','objectBoundingBox');
  const rect=document.createElementNS(ns,'rect');
  rect.setAttribute('width','1');rect.setAttribute('height','1');rect.setAttribute('fill','url(#'+fade.id+')');
  mask.append(rect);defs.append(fade,mask);
  const mirror=document.createElementNS(ns,'use');
  mirror.setAttribute('aria-hidden','true');mirror.setAttribute('href','#'+words.id);
  mirror.setAttribute('mask','url(#'+mask.id+')');
  svg.append(defs,mirror);
  const place=(top:number,h:number)=>{
    mirror.setAttribute('transform','translate(0 '+(2*(top+h)+1)+') scale(1 -1)');
    const span=Math.max(height,h*1.85+2);
    svg.setAttribute('viewBox',[0,top+h*.9-span/2,width,span].join(' '));
  };
  place(height*.26,height*.34);
  requestAnimationFrame(()=>{
    if(!svg.isConnected)return;
    const box=words.getBBox();
    if(box.height>0)place(box.y,box.height);
  });
}
