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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { cloneWordElement } from './word-dom.js';
import { wordMenuBranch } from './word-native-menu.js';
import type { WordWorkbench } from './word-workbench.js';
import { optionalField, itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { cm, pts, changes, flag, openWordSettings, opt, unit, wordCentimeters, wordLauncher, type Field, type Values } from './word-settings.js';

// Centimeters, short edge first. The menu and page setup dialog use the same
// list so a named size survives rotation and the twip round trip.
export const wordPaperSizes: readonly (readonly [Caption, number, number])[] = [
  [['A4','A4'],21,29.7], [['A3','A3'],29.7,42], [['A5','A5'],14.8,21],
  [['B5 (JIS)','B5 (JIS)'],18.2,25.7], [['Letter','Letter'],21.59,27.94], [['Legal','Legal'],21.59,35.56],
  [['8开','8K'],26,36.8], [['16开','16K'],18.4,26], [['大16开','Large 16K'],21,28.5],
  [['32开','32K'],13,18.4], [['大32开','Large 32K'],14,20.3],
  [['3号信封','Envelope No. 3'],12.5,17.6], [['5号信封','Envelope No. 5'],11,22],
  [['6号信封','Envelope No. 6'],12,23], [['7号信封','Envelope No. 7'],16.2,22.9], [['9号信封','Envelope No. 9'],22.9,32.4],
];

const sides = [
  ['top',['上（厘米）','Top (cm)']],['bottom',['下（厘米）','Bottom (cm)']],
  ['left',['左（厘米）','Left (cm)']],['right',['右（厘米）','Right (cm)']],
] as const;
const title:Caption = ['页面设置','Page setup'];

export function wordPageControls(view:WordWorkbench, sections:Fields[], id:string, layout:Fields,
  enabled:boolean, selection:boolean, sectionBreak:WordCommand<'word.insertSectionBreak'>|undefined, context:{flags:Fields;oddEven:boolean;index:number;length:number;fontSize:number;
    selected?:{from:number;to:number;start:number;end:number;blocks:Fields[]}}) {
  const {tools} = view;
  const margins = object(layout.margins);
  const current = Math.max(0,sections.findIndex(item=>item.id === id));
  const atStart = sectionBreak?.offset===0 && context.index===sections[current]?.startBlockIndex;
  const atNext = !atStart && current+1<sections.length && sectionBreak?.offset===context.length &&
    context.index+1===sections[current]?.endBlockIndex;
  const split = !atStart && !atNext;
  const side = (s:string) => typeof margins[s] === 'number' ? numeric(margins[s]) : 72;
  const invalid = () => new Error(tools.label(['边距和分栏必须在纸张范围内，请调整数值。','Margins and columns must fit on the page.']));
  const validate = (m:Fields,w:number,h:number,gutter:number) => {
    if (w - numeric(m.left) - numeric(m.right) - gutter < 1)
      throw new Error(tools.label(['左右边距与装订线之和必须小于纸张宽度。','Left and right margins and gutter must fit the paper width.']));
    if (h - numeric(m.top) - numeric(m.bottom) < 1)
      throw new Error(tools.label(['上下边距与顶部装订线之和必须小于纸张高度。','Top and bottom margins and gutter must fit the paper height.']));
  };
  const width = numeric(layout.width) || 612, height = numeric(layout.height) || 792;
  const marginCommand = (patch:Record<string,number>) => {
    const top = context.flags.gutterAtTop === true && !context.flags.mirrorMargins;
    const gutter = numeric(layout.gutter);
    validate({...margins,...patch},width,height-(top?gutter:0),top?0:gutter);
    return {kind:'word.setSectionLayout' as const,sectionId:id,margins:patch};
  };
  const pointMargins = (values:Values) => {
    const patch:Record<string,number> = {};
    for (const [key] of sides) {
      const raw = values[key]?.trim(), value = Number(raw);
      if (!raw || !Number.isFinite(value) || value < 0 || value > pts(352)) {
        throw new Error(tools.label(['请输入非负的有效页边距。','Enter a valid, nonnegative margin.']));
      }
      const points = Math.round(value*20)/20;
      if (points !== side(key)) patch[key] = points;
    }
    return marginCommand(patch);
  };
  const quick = wordCentimeters(tools,sides.map(([key,name])=>({
    name,value:side(key),wheel:true,update:value=>marginCommand({[key]:value}),
  })),enabled && !selection,.1);
  const columns = object(layout.columns), items = records(columns.items);
  const count = numeric(columns.count) || 1;
  const spacing = Number(columns.spacing ?? items[0]?.spacing ?? 36);
  const presets = opt(['1','一栏','One'],['2','两栏','Two'],['3','三栏','Three'],['left','偏左','Left'],['right','偏右','Right']);
  const presetColumns = (key:string, available:number, gap:number, separator:boolean) => {
    const unequal = key==='left' || key==='right';
    const n = unequal ? 2 : Number(key);
    const room = available-gap*(n-1);
    if (!Number.isInteger(n) || n<1 || n>45 || !Number.isFinite(room) || room<n || gap<0) throw invalid();
    const first = Math.round(room*(key==='left'?1:2)/3*20)/20;
    return {count:n,spacing:gap,separator:n>1 && separator,
      ...(unequal ? {items:[{width:first,spacing:gap},{width:room-first}]} : {})};
  };
  // Isolate the selected material from the end first. The original paragraph
  // then keeps its id and the leading split still uses the original offset.
  const selectedLayout = (() => {
    const range = context.selected;
    const section = sections[current];
    if (!selection || !range || !section) return;
    const {from,to,start,end,blocks} = range;
    const first = numeric(section.startBlockIndex), last = numeric(section.endBlockIndex)-1;
    if (from<first || to>last || from===to && end<=start) return;
    const splits: WordDocumentEditCommand[] = [];
    const splitAt = (index:number,offset:number) => {
      if (offset===0 && index>first) {
        index--;
        offset=stringValue(blocks[index]?.text).length;
      }
      const block=blocks[index];
      if (block?.type!=='paragraph' || !block.id || block.parentContentControlId || block.wordAltChunkPath) return false;
      splits.push({kind:'word.insertSectionBreak' as const,paragraphId:stringValue(block.id),offset,sectionStart:'continuous'});
      return true;
    };
    if ((to<last || end<stringValue(blocks[to]?.text).length) && !splitAt(to,end)) return;
    const leading = from>first || start>0;
    if (leading && !splitAt(from,start)) return;
    const sectionId='word:section:'+(current+Number(leading));
    return (patch:Fields,firstPage?:boolean,extra: WordDocumentEditCommand[]=[]) => changes([...splits,
      ...(Object.keys(patch).length?[{kind:'word.setSectionLayout' as const,sectionId,...patch}]:[]),
      ...(firstPage===undefined?[]:[{kind:'word.editPageStory' as const,sectionId,action:'firstPage' as const,enabled:firstPage}]),...extra]);
  })();
  const open = (anchor:HTMLElement, columnTab=false, paperTab=false) => {
    const grid = object(layout.grid);
    const scope = [
      ...(columnTab && selectedLayout ? opt(['selection','所选文字','Selected text']) : []),
      ...(sections.length>1 ? opt(['one','本节','This section']) : []),
      ...opt(['all','整篇文档','Whole document']),
      ...(sectionBreak && !selection && context.index >= 0 ? opt(['after','插入点之后','From this point forward']) : []),
    ];
    const measure = (d:Values) => {
      // Unchanged display values must not round the original paper dimensions twice.
      const read = (key:string,pt:number) => Number(d[key])===cm(pt) ? pt : pts(Number(d[key]));
      const w = read('pageWidth',width), h = read('pageHeight',height);
      const horizontal = d.orientation === 'landscape';
      const wide = horizontal ? Math.max(w,h) : Math.min(w,h);
      const tall = horizontal ? Math.min(w,h) : Math.max(w,h);
      const margin = (key:string) => read(key,side(key));
      const m = {top:margin('top'),bottom:margin('bottom'),left:margin('left'),right:margin('right')};
      const gutter = read('gutter',numeric(layout.gutter));
      const top = d.binding!=='mirror' && d.gutterPosition==='top';
      return {wide,tall,m,gutter,top,available:wide - m.left - m.right - (top?0:gutter)};
    };
    const columnInput:Field[] = [];
    const custom = () => ({preset:'custom'});
    const syncPreset = (d:Values):Values => {
      if (d.preset==='custom') return {};
      const unequal = d.preset==='left' || d.preset==='right';
      const values:Values = {count:unequal?'2':d.preset ?? '1',equal:String(!unequal)};
      if (unequal) {
        const space = Math.max(0,measure(d).available-Number(d.spacing));
        const first = Math.round(space*(d.preset==='left'?1:2)/3*20)/20;
        Object.assign(values,{w0:String(first),w1:String(space-first),s0:d.spacing});
      }
      return values;
    };
    const maxColumns = 45;
    const countOf=(d:Values)=>Math.min(maxColumns,Math.max(1,Math.trunc(Number(d.count)||1)));
    const gapAt=(d:Values,i:number)=>d.equal==='true'?Number(d.spacing):Number(d['s'+i]??d.spacing);
    // Explicit widths take priority. Share the remainder in the manuscript's proportions.
    const derivedWidth=(d:Values,dirty:ReadonlySet<string>,index:number)=>{
      const n=countOf(d);
      if(index>=n) return;
      let remaining=measure(d).available;
      let weights=0;
      const weight=(i:number)=>d.equal==='false' && n===items.length ? numeric(items[i]?.width)||1 : 1;
      for(let i=0;i<n;i++){
        if(i<n-1) remaining-=gapAt(d,i);
        if(d.equal==='false' && dirty.has('w'+i)) remaining-=Number(d['w'+i]);
        else weights+=weight(i);
      }
      return Math.max(0,Math.round(remaining*weight(index)/Math.max(weights,1)*20)/20);
    };
    for(let i=0;i<maxColumns;i++){
      columnInput.push({...unit('w'+i,[`第 ${i+1} 栏宽（磅）`,`Width ${i+1} (pt)`],items[i]?.width??0,.05,10000),
        visible:d=>i<countOf(d),disabled:d=>d.equal==='true'||countOf(d)<2,link:custom,
        derive:(d,dirty)=>derivedWidth(d,dirty,i)});
      if(i<maxColumns-1) columnInput.push({...unit('s'+i,[`栏后距 ${i+1}（磅）`,`Gap ${i+1} (pt)`],items[i]?.spacing??spacing),
        visible:d=>i<countOf(d)-1,disabled:d=>d.equal==='true',link:custom});
    }
    const textHeight = (draft:Values) => {
      const {tall,m,gutter,top}=measure(draft);
      return tall-numeric(m.top)-numeric(m.bottom)-(top?gutter:0);
    };
    const pageSizes=[...opt(['custom','自定义','Custom']),
      ...wordPaperSizes.map(([caption,w,h])=>[w+'/'+h,caption] as const)];
    const paperSize=(w:number,h:number)=>pageSizes.find(([value])=>{
      const [small,large]=value.split('/').map(Number);
      if(small===undefined || large===undefined)return false;
      return Math.abs(Math.min(w,h)-small)<.02 && Math.abs(Math.max(w,h)-large)<.02;
    })?.[0]??'custom';
    const editDimensions=(d:Values)=>({paperSize:paperSize(Number(d.pageWidth),Number(d.pageHeight)),
      orientation:Number(d.pageWidth)>Number(d.pageHeight)?'landscape':'portrait'});
    const horizontalGutter = layout.rightToLeftGutter===true ? 'right' : 'left';
    const dialog = openWordSettings(tools,anchor,title,[
      {name:['页边距','Margins'],fields:[
        ...sides.map(([s,name])=>unit(s,name,cm(side(s)),0,352)),
        unit('gutter',['装订线（厘米）','Gutter (cm)'],cm(numeric(layout.gutter)),0,352),
        {key:'gutterPosition',title:['装订线位置（整篇）','Gutter position (document)'],
          value:context.flags.gutterAtTop?'top':horizontalGutter,
          options:opt(horizontalGutter==='right'?['right','右','Right']:['left','左','Left'],['top','上','Top']),
          disabled:d=>d.binding==='mirror',inheritedValue:horizontalGutter},
        {key:'orientation',title:['方向','Orientation'],value:layout.orientation ?? (width>height?'landscape':'portrait'),
          options:opt(['portrait','纵向','Portrait'],['landscape','横向','Landscape']),
          link:(d):Values=>(d.orientation==='landscape')!==(Number(d.pageWidth)>Number(d.pageHeight))
            && d.pageHeight && d.pageWidth ? {pageWidth:d.pageHeight,pageHeight:d.pageWidth}:{} },
        {key:'binding',title:['多页（整篇）','Multiple pages (document)'],value:context.flags.mirrorMargins?'mirror':'left',
          options:opt(['left','普通','Normal'],['mirror','对称页边距','Mirror margins'])},
        {key:'scope',title:['应用于','Apply to'],value:scope[0]?.[0],options:scope},
      ]},
      {name:['纸张','Paper'],initial:paperTab,fields:[
        {key:'paperSize',title:['纸张大小','Paper size'],value:paperSize(cm(width),cm(height)),
          options:pageSizes,link:(d):Values=>{
              const [short,long]=(d.paperSize ?? '').split('/');
              return !short || !long?{}:d.orientation==='landscape'?{pageWidth:long,pageHeight:short}:{pageWidth:short,pageHeight:long};
          }},
        {...unit('pageWidth',['宽度（厘米）','Width (cm)'],cm(width),1,352),link:editDimensions},
        {...unit('pageHeight',['高度（厘米）','Height (cm)'],cm(height),1,352),link:editDimensions},
      ]},
      {name:['版式','Layout'],fields:[
        {key:'sectionStart',title:['节的起始位置','Section start'],value:layout.sectionStart??'nextPage',
          options:opt(['nextPage','下一页','Next page'],['continuous','连续','Continuous'],['oddPage','奇数页','Odd page'],['evenPage','偶数页','Even page'])},
        flag('firstPage',['首页不同','Different first page'],sections[current]?.differentFirstPage===true),
        flag('oddEven',['奇偶页不同（整篇）','Different odd and even pages (document)'],context.oddEven),
        {key:'verticalAlignment',title:['垂直对齐方式','Vertical alignment'],value:layout.verticalAlignment??'top',
          options:opt(['top','顶端对齐','Top'],['center','居中','Center'],['both','两端对齐','Justified'],['bottom','底端对齐','Bottom'])},
        unit('headerDistance',['页眉距顶端（厘米）','Header (cm)'],cm(numeric(layout.headerDistance)),0,352),
        unit('footerDistance',['页脚距底端（厘米）','Footer (cm)'],cm(numeric(layout.footerDistance)),0,352),
      ]},
      {name:['文档网格','Document grid'],fields:[
        {key:'grid',title:['网格类型','Grid type'],value:grid.type??'default',options:opt(['default','无网格','None'],['lines','只指定行','Lines'],
          ['linesAndChars','指定行和字符','Lines and characters'],['snapToChars','文字对齐字符','Snap to characters'])},
        {...unit('pitch',['网格行距（磅）','Pitch (pt)'],grid.linePitch??18,.05),disabled:d=>d.grid==='default',
          alternate:'lines',derive:(d,dirty)=>dirty.has('lines')?Math.round(textHeight(d)/Number(d.lines)*20)/20:undefined},
        {...unit('lines',['每页行数','Lines/page'],Math.max(1,Math.floor((height-side('top')-side('bottom'))/(numeric(grid.linePitch)||18))),1,1000),
          step:1,disabled:d=>d.grid==='default',alternate:'pitch',
          derive:d=>Math.max(1,Math.floor(textHeight(d)/Number(d.pitch)))},
        {...unit('characters',['每行字符数','Characters per line'],Math.max(1,Math.floor((width-side('left')-side('right')-numeric(layout.gutter)) /
          Math.max(.1,context.fontSize+numeric(grid.characterSpace)/4096))),1,2000),step:1,disabled:d=>d.grid==='default'||d.grid==='lines',
          alternate:'charSpace',derive:d=>Math.max(1,Math.floor(measure(d).available/Math.max(.1,context.fontSize+Number(d.charSpace))))},
        {...unit('charSpace',['附加字距（磅）','Extra space (pt)'],numeric(grid.characterSpace)/4096,-100,100),
          disabled:d=>d.grid==='default'||d.grid==='lines',alternate:'characters',explicit:grid.characterSpace===undefined,
          derive:(d,dirty)=>dirty.has('characters')?Number((measure(d).available/Number(d.characters)-context.fontSize).toFixed(3)):undefined},
      ]},
      {name:['分栏','Columns'],initial:columnTab,fields:[
        {key:'preset',title:['栏宽预设','Preset'],value:presets.some(([key])=>key===preset)?preset:'custom',
          options:[...opt(['custom','自定义','Custom']),...presets],link:syncPreset},
        {...unit('count',['栏数','Columns'],count,1,maxColumns),step:1,link:custom},
        {...unit('spacing',['间距（磅）','Gap (pt)'],spacing),disabled:d=>countOf(d)<2,
          link:d=>({...Object.fromEntries(Array.from({length:countOf(d)-1},(_,i)=>['s'+i,d.spacing ?? ''])),...syncPreset(d)})},
        {...flag('equal',['栏宽相等','Equal widths'],!items.length,d=>countOf(d)<2),link:custom},
        flag('separator',['分隔线','Separator'],columns.separator === true,d=>countOf(d)<2),
        ...columnInput,
      ]},
    ],(d,dirty)=>{
      dirty.delete('scope');
      if (!dirty.size) return;
      const {wide,tall,m,gutter,available,top} = measure(d);
      const after = d.scope === 'after';
      if (!after || !atNext) validate(m,wide,tall-(top?gutter:0),top?0:gutter);
      const changed:Fields = {};
      for (const key of ['gutter','headerDistance','footerDistance','pageWidth','pageHeight']) if (dirty.has(key)) changed[key] = pts(Number(d[key]));
      if ((dirty.has('headerDistance')||dirty.has('footerDistance')||dirty.has('pageHeight')||dirty.has('orientation')) &&
          Math.max(pts(Number(d.headerDistance)),m.top+(top?gutter:0)) + Math.max(pts(Number(d.footerDistance)),m.bottom) >= tall)
        throw new Error(tools.label(['页眉和页脚之间必须保留正文空间。','Leave space for text between the header and footer.']));
      for (const key of ['orientation','sectionStart','verticalAlignment']) if (dirty.has(key)) changed[key] = d[key];
      const update = sides.filter(([s])=>dirty.has(s)).map(([s])=>[s,m[s]] as const);
      if (update.length) changed.margins = Object.fromEntries(update);
      // A gutter that fits the current sheet can leave no text area in another section.
      // Position is document-wide, while width and margins only apply to the target range.
      const boundsChanged = update.length>0 || ['orientation','gutter','pageWidth','pageHeight'].some(key=>dirty.has(key));
      const topChanged = top !== (context.flags.gutterAtTop===true && !context.flags.mirrorMargins);
      for (const [index,section] of sections.entries()) {
        const targeted = index!==current && (d.scope==='all' || after && index>current);
        const keepOriginal = index!==current || after && !atStart || d.scope==='selection';
        if (!(targeted && boundsChanged) && !(topChanged && keepOriginal)) continue;
        const base = object(section.pageLayout);
        const patch:Fields = targeted ? changed : {};
        const w = numeric(patch.pageWidth ?? base.width) || 612;
        const h = numeric(patch.pageHeight ?? base.height) || 792;
        const swap = patch.orientation==='landscape' && w<h || patch.orientation==='portrait' && w>h;
        const space = numeric(patch.gutter ?? base.gutter);
        try {
          validate({...object(base.margins),...object(patch.margins)},swap?h:w,(swap?w:h)-(top?space:0),top?0:space);
        } catch (error) {
          const label = tools.label(['第 '+(index+1)+' 节','Section '+(index+1)]);
          throw new Error(label+' · '+(error instanceof Error?error.message:String(error)));
        }
      }
      const gridFor = (source:Fields) => {
        if (d.grid==='default') return null;
        const pitch = dirty.has('lines') ? (tall-m.top-m.bottom-(top?gutter:0))/Number(d.lines) : Number(d.pitch);
        // A pitch edit keeps each section's own increment, including an omitted value.
        const space = dirty.has('characters') ? Math.round((available/Number(d.characters)-context.fontSize)*4096) :
          dirty.has('charSpace') ? Math.round(Number(d.charSpace)*4096) : source.characterSpace;
        return {type:d.grid,linePitch:pitch,
          ...(space!==undefined && (d.grid!=='lines'||source.type==='lines') ? {characterSpace:space} : {})};
      };
      if (['grid','pitch','lines','charSpace','characters'].some(k=>dirty.has(k))) changed.grid=gridFor(grid);
      if (['count','spacing','separator','equal','preset',...columnInput.map(f=>f.key)].some(k=>dirty.has(k))) {
        const n = Number(d.count), gap = Number(d.spacing);
        if (d.equal==='true' || n===1) {
          changed.columns = presetColumns(String(n), available,gap,d.separator==='true');
        } else {
          const values = Array.from({length:n},(_,i)=>({width:Number(d['w'+i]),
            ...(i+1<n?{spacing:gapAt(d,i)}:{})}));
          const total = values.reduce((sum,v)=>sum+v.width+(v.spacing??0),0);
          const spare = Math.round((available-total)*20)/20;
          if (values.some(item=>item.width<.05) || Math.abs(spare)>n*.025+.001) throw invalid();
          const last=values.findLastIndex((_,i)=>!dirty.has('w'+i));
          if(last>=0) itemAt(values, last).width+=spare;
          else if(spare<0) throw invalid();
          changed.columns = {count:n,spacing:gap,separator:d.separator==='true',items:values};
        }
      }
      const bindingChanged = dirty.has('binding') || dirty.has('gutterPosition');
      const global = bindingChanged ? {mirrorMargins:d.binding==='mirror',gutterAtTop:top} : {};
      const firstPage=dirty.has('firstPage')?d.firstPage==='true':undefined;
      const extras: WordDocumentEditCommand[]=dirty.has('oddEven')?[{kind:'word.editPageStory' as const,action:'oddEven',enabled:d.oddEven==='true'}]:[];
      if (!Object.keys(changed).length && firstPage===undefined) {
        if (bindingChanged) extras.unshift({kind:'word.setSectionLayout' as const,sectionId:id,...global});
        return extras.length?changes(extras):undefined;
      }
      if (d.scope === 'selection' && selectedLayout) return selectedLayout({...changed,...global},firstPage,extras);
      const ids = d.scope === 'all' ? sections.map(s=>stringValue(s.id)) : after ?
        Array.from({length:sections.length-current-Number(atNext)},(_,i)=>'word:section:'+(current+Number(!atStart)+i)) : [id];
      const commands: WordDocumentEditCommand[] = [];
      if (after && split && sectionBreak) commands.push(sectionBreak);
      const firstSource = d.scope==='all' ? 0 : current+Number(after&&atNext);
      for (const [index,sectionId] of ids.entries()) {
        if (Object.keys(changed).length || index===0 && bindingChanged) {
          const source = firstSource+index;
          const patch = changed.grid && source!==current
            ? {...changed,grid:gridFor(object(object(sections[source]?.pageLayout).grid))} : changed;
          commands.push({kind:'word.setSectionLayout' as const,sectionId,...patch,...(index?{}:global)});
        }
        if (firstPage!==undefined) commands.push({kind:'word.editPageStory' as const,sectionId,action:'firstPage',enabled:firstPage});
      }
      commands.push(...extras);
      return changes(commands);
    },(node,d)=>{
      const {wide,tall,m,gutter,top,available} = measure(d);
      const n = countOf(d);
      node.textContent = '';
      for (const [key,ordinary,mirror] of [['left',sides[2][1],['内侧（厘米）','Inside (cm)']],['right',sides[3][1],['外侧（厘米）','Outside (cm)']]] as const) {
        const control=node.closest('dialog')?.querySelector<HTMLInputElement>('input[name="'+key+'"]');
        if (control?.previousElementSibling) {
          const caption=tools.label(d.binding==='mirror'?mirror:ordinary);
          control.previousElementSibling.textContent=caption;
          control.setAttribute('aria-label',caption);
        }
      }
      const paper = document.createElement('div');
      paper.className = 'word-page-sample';
      const scale = 98 / Math.max(wide,tall,1);
      if (d.grid && d.grid !== 'default') {
        // Draw the same grid in every tab, scaled with the draft paper size.
        const row = Math.max(1, numeric(Number(d.pitch)) * scale);
        const cell = Math.max(1, (context.fontSize + numeric(Number(d.charSpace))) * scale);
        paper.dataset.grid = d.grid;
        paper.style.setProperty('--word-sample-grid', cell + 'px ' + row + 'px');
      }
      Object.assign(paper.style,{width:wide*scale+'px',height:tall*scale+'px',padding:[m.top,m.right,m.bottom,m.left].map(pt=>numeric(pt)*scale+'px').join(' '),gap:Math.min(10,Number(d.spacing)*scale)+'px'});
      const equal=d.equal==='true';
      const assigned=Array.from({length:n},(_,j)=>Number(d['w'+j]) || 0);
      const gaps=Array.from({length:n-1},(_,j)=>Number(d['s'+j]??d.spacing));
      const remaining=available-gaps.reduce((a,b)=>a+b,0)-assigned.reduce((a,b)=>a+b,0);
      const autoWidth=Math.max(1,remaining/Math.max(1,assigned.filter(x=>!x).length));
      for (let i=0;i<n;i++) {
        const column = document.createElement('span');
        if (d.verticalAlignment==='center'||d.verticalAlignment==='bottom') {
          column.style.height='55%';
          column.style.alignSelf=d.verticalAlignment==='center'?'center':'end';
        }
        const width=assigned[i]||autoWidth;
        column.style.flex=stringValue(equal?1:width);
        if (!equal) {
          paper.style.gap='0';
          if (i<n-1) column.style.marginInlineEnd=numeric(gaps[i])*scale+'px';
        }
        if (d.separator==='true' && i>0) column.style.borderInlineStart='1px solid currentColor';
        paper.append(column);
      }
      paper.style.paddingTop = (numeric(m.top)+(top?gutter:0))*scale+'px';
      if (!top) {
        if (layout.rightToLeftGutter===true) paper.style.paddingRight = (numeric(m.right)+gutter)*scale+'px';
        else paper.style.paddingLeft = (numeric(m.left)+gutter)*scale+'px';
      }
      if (d.binding === 'mirror') {
        const even = cloneWordElement(paper, HTMLElement, true);
        even.style.paddingRight = paper.style.paddingLeft;
        even.style.paddingLeft = paper.style.paddingRight;
        node.append(tools.label(['偶','Even']),even,tools.label(['奇','Odd']));
      }
      node.append(paper);
      const first = current+Number(!atStart)+1;
      if (d.scope === 'after') node.append(tools.label(split?['新分节','Insert section']:['沿用现有节','Keep sections']) + ' · ' + first + '–' + (sections.length+Number(split)));
      else if (sections.length>1) node.append(d.scope==='all' ? '1–'+sections.length : String(current+1));
      if (available<1 || tall-numeric(m.top)-numeric(m.bottom)-(top?gutter:0)<1) node.append(invalid().message);
    },view.holdWordColorTarget?.());
    const defaults = document.createElement('button');
    defaults.className = 'word-page-default';
    defaults.type = 'button';
    defaults.disabled = true;
    defaults.ariaLabel = defaults.textContent = tools.label(['默认','Default']);
    defaults.title = tools.label(['暂不支持保存为新文档的默认页面设置。','Saving page settings as defaults for new documents is unavailable.']);
    defaults.setAttribute('aria-description',defaults.title);
    dialog.querySelector('.word-settings-footer')?.prepend(defaults);
  };
  const launch = wordLauncher(tools,title,anchor=>open(anchor),enabled);
  const available = width-side('left')-side('right')-(context.flags.gutterAtTop && !context.flags.mirrorMargins?0:numeric(layout.gutter));
  const ratio = numeric(items[0]?.width)/numeric(items[1]?.width);
  const preset = !items.length ? String(count) : items.length!==2 ? '' : Math.abs(ratio-.5)<.005?'left':Math.abs(ratio-2)<.005?'right':'';
  const blocked = selection && !selectedLayout;
  const unavailable = blocked ? tools.label(['请在同一节的正文中选择文字，或先将选区收为插入点。','Select body text within one section or collapse the selection first.']) : undefined;
  const button = tools.menu(['分栏','Columns'],'columns-2',enabled ? [
    ...presets.map(([key,caption])=>({
      label:tools.label(caption),checked:key===preset,
      disabled:blocked,...optionalField('disabledReason', unavailable),
      sample:()=>{
        const preview=document.createElement('span');
        preview.className='word-column-preset';
        preview.setAttribute('aria-hidden','true');
        const widths=key==='left'?[1,2]:key==='right'?[2,1]:Array<number>(Number(key)).fill(1);
        for (const width of widths) {
          const stripe=document.createElement('span');
          stripe.style.flex=String(width);
          preview.append(stripe);
        }
        return preview;
      },
      run:()=>tools.app.act(()=>{
        const patch={columns:presetColumns(key,available,spacing,columns.separator===true)};
        const command = selection ? selectedLayout?.(patch) : {kind:'word.setSectionLayout' as const,sectionId:id,...patch};
        if (command) return tools.dispatch(command);
        return undefined;
      }),
    })),
    {label:tools.label(['更多分栏','More columns']),separated:true,disabled:blocked,...optionalField('disabledReason', unavailable),run:()=>open(button,true)},
  ]:[],false,'position');
  const presetsCm:[Caption,number,number][]=[
    [['普通','Normal'],2.54,3.18],[['窄','Narrow'],1.27,1.27],[['适中','Moderate'],2.54,1.91],[['宽','Wide'],2.54,5.08],
  ];
  const marginMenu=tools.menu(['页边距预设','Margin presets'],'chevron-down',enabled && !selection ? [
    ...presetsCm.map(([caption,vertical,horizontal])=>{
      const margins={top:pts(vertical),bottom:pts(vertical),left:pts(horizontal),right:pts(horizontal)};
      const mirror=context.flags.mirrorMargins===true;
      const top=context.flags.gutterAtTop===true && !mirror;
      const gutter=numeric(layout.gutter);
      const label=tools.label(caption)+'  '+tools.label([
        '上下 '+vertical+'，'+(mirror?'内外':'左右')+' '+horizontal+' 厘米',
        'Top/bottom '+vertical+', '+(mirror?'inside/outside':'left/right')+' '+horizontal+' cm',
      ]);
      return {label,
        sample:()=>{
          const sample=document.createElement('span');
          sample.className='word-margin-preset';
          sample.setAttribute('aria-hidden','true');
          const scale=40/Math.max(width,height);
          for (const even of mirror?[true,false]:[false]) {
            const page=document.createElement('span');
            const inside=top?'top':(even!==(layout.rightToLeftGutter===true)?'right':'left');
            const padding={...margins};
            padding[inside]+=gutter;
            Object.assign(page.style,{width:width*scale+'px',height:height*scale+'px',
              padding:[padding.top,padding.right,padding.bottom,padding.left].map(v=>v*scale+'px').join(' ')});
            sample.append(page);
          }
          return sample;
        },
        checked:Object.entries(margins).every(([s,v])=>cm(side(s))===cm(v)),
        run:()=>tools.app.act(async()=>{
          validate(margins,width,height-(top?gutter:0),top?0:gutter);
          await tools.dispatch({kind:'word.setSectionLayout',sectionId:id,margins});
        })};
    }),
    {label:tools.label(['自定义页边距','Custom margins']),separated:true,run:()=>open(marginMenu)},
  ]:[],true,'position');
  wordMenuBranch(button,(section,activate)=>[
    {section,group:tools.label(['纸张和分栏','Orientation and columns']),label:tools.label(['分栏','Columns']),run:()=>activate(button)},
    {section:tools.label(['格式','Format']),label:tools.label(['分栏…','Columns…']),disabled:blocked,run:()=>open(button,true)},
  ]);
  return {quick,launch,columns:button,marginMenu,pointMargins,openSetup:open,openPaper:(anchor:HTMLElement)=>open(anchor,false,true)};
}
