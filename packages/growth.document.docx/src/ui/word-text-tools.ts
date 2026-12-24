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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordRibbonCommand, WordTools } from './word-tools.js';
import { newWordParagraphId } from './word-paragraphs.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import { optionalField, type Fields, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import { paintWordEastAsianLayout } from './word/render/word-typography-layout.js';
import { changes, openWordSettings, opt } from './word-settings.js';
import { wordMenuBranch, type WordMenuEntry } from './word-native-menu.js';
import { openWordThesis } from './word-thesis.js';

type Part = { paragraph?: Fields; start:number; end:number };
const full = (paragraph:Fields): Part => ({paragraph,start:0,end:stringValue(paragraph.text).length});

export function wordTextTools(tools:WordTools, word:Fields, parts:Part[], aligned:Fields[], enabled:boolean,
  patch:(props:Fields)=>WordRibbonCommand|undefined,glyphSize:number,hold?:()=> (()=>void)|undefined) {
  const body = records(word.blocks);
  // A range can include cells. Only direct body paragraphs are eligible and a table still
  // separates its neighbouring paragraphs when planning a join or inserting a separator.
  const selectedIds=new Set(aligned.map(p=>p.id));
  const selectedBody=body.filter(p=>p.type==='paragraph' && selectedIds.has(p.id));
  const selected = parts.filter(p=>p.paragraph && p.start < p.end);
  const first = parts[0];
  const value = first && stringValue(first.paragraph?.text).slice(first.start,first.end) || '';
  const caption:Caption = ['中文版式','Chinese typography'];
  const transform = (p:Part,action:string) => ({kind:'word.transformText' as const,action,paragraphId:stringValue(p.paragraph?.id),
    expected:stringValue(p.paragraph?.text),startOffset:p.start,endOffset:p.end});
  const disabledTypography=!enabled || !first?.paragraph || parts.length!==1;
  const count=Array.from(value).length;
  const canSet=(action:string)=>action!=='enclose'&&action!=='combine'
    || count<=(action==='combine'?6:2) && /^[\p{L}\p{N}]+$/u.test(value);
  const effectiveSize=(draft:Record<string,string>)=>{
    const size=Number(draft.glyphSize);
    return draft.action==='enclose' && draft.fit==='shrink' ? Math.max(1,Math.round(size*2/1.55)/2) : size;
  };
  const openTypography = (anchor:HTMLElement,mode='enclose',title=caption)=>{
    openWordSettings(tools,anchor,title,[{name:['字符','Characters'],submitDisabled:d=>!canSet(d.action ?? ''),fields:[
      {key:'action',title:['版式','Layout'],value:mode,options:opt(['enclose','带圈字符','Enclose characters'],
        ['combine','合并字符','Combine characters'],['uncover','还原带圈字符','Remove enclosure'],['restore','取消合并字符','Separate characters'])},
      {key:'symbol',title:['外圈','Enclosure'],value:'○',options:['○','□','△','◇'].map(c=>[c,[c,c]] as const),disabled:d=>d.action!=='enclose'},
      {key:'fit',title:['圈号样式','Enclosure style'],value:'enlarge',visible:d=>d.action==='enclose',
        options:opt(['enlarge','放大圈号','Enlarge symbol'],['shrink','缩小文字','Shrink text'])},
      {key:'arrange',title:['排列','Arrangement'],value:'',visible:d=>d.action==='combine',
        options:opt(['','原间距','Keep spacing'],['-0.5','紧凑（−0.5 磅）','Tight (−0.5 pt)'],['0','标准','Normal'],['1','宽松（1 磅）','Loose (1 pt)'])},
      {key:'glyphSize',title:['字形大小（磅）','Character size (pt)'],value:glyphSize,type:'number',
        min:1,max:1638,step:.5,required:true,disabled:d=>d.action!=='enclose'&&d.action!=='combine'},
    ]}],d=>{
      if (!first?.paragraph || !canSet(d.action ?? '')) return;
      if (d.action === 'uncover') return transform(first,'uncover');
      if (d.action === 'restore') return patch({eastAsianLayout:{vertical:false,combine:false,combineBrackets:'none'}});
      const size=effectiveSize(d);
      const format=size!==glyphSize?{fontSize:size}:{};
      return d.action==='combine' ? patch({...format,...(d.arrange?{characterSpacing:Number(d.arrange)}:{}),
        eastAsianLayout:{vertical:false,combine:true,combineBrackets:'none'}})
        : {...transform(first,'enclose'),...optionalField('symbol',d.symbol),...format};
    },(node,d)=>{
      if (!canSet(d.action ?? '')) {
        node.textContent=tools.label(d.action==='combine'?['请选择一至六个字母、汉字或数字','Select 1–6 letters or digits']
          :['请选择一至两个字母、汉字或数字','Select 1–2 letters or digits']);
        return;
      }
      const span=element('span','',value);
      const size=d.action==='enclose'||d.action==='combine'?effectiveSize(d):glyphSize;
      if(size>0)span.style.fontSize=Math.round(size*2)/2+'pt';
      if (d.action === 'enclose') span.dataset.wordEnclosure = d.symbol;
      if (d.action === 'combine') {
        if(d.arrange)span.style.letterSpacing=d.arrange+'pt';
        paintWordEastAsianLayout(span,{combine:true,combineBrackets:'none'},false,false);
      }
      node.replaceChildren(span);
    });
  };
  const twoLines=tools.form(['双行合一','Two lines in one'],'between-horizontal-start',[
    {id:'brackets',label:['括号样式','Brackets'],value:'none',options:[
      ['none',['无','None']],['round',['圆括号','Round']],['square',['方括号','Square']],
      ['angle',['尖括号','Angle']],['curly',['花括号','Curly']],
    ]},
    {id:'action',label:['操作','Action'],value:'apply',options:[
      ['apply',['双行合一','Combine']],['restore',['恢复单行','Restore single line']],
    ]},
  ], !disabledTypography && count>=2 && !/[\t\r\n]/u.test(value) && patch({eastAsianLayout:{combine:true}})
    ? values=>{const change=patch({eastAsianLayout:{vertical:false,combine:values.action!=='restore',
      combineBrackets:values.action==='restore'?'none':values.brackets}});
      if (!change) throw new Error(tools.label(['请先选择可编辑的文字','Select editable text first']));
      return change;
    }:undefined,'position',(form,read)=>{
    const preview=element('div','word-two-lines-preview');
    preview.setAttribute('aria-label',tools.label(['双行预览','Two-line preview']));
    form.insertBefore(preview,form.querySelector('button[type=submit]'));
    const update=()=>{
      const values=read(),span=element('span','',value);
      span.style.fontSize=glyphSize+'pt';
      if(values.action!=='restore')paintWordEastAsianLayout(span,{combine:true,combineBrackets:values.brackets},false,false);
      preview.replaceChildren(span);
    };
    update();form.addEventListener('change',update);
    return undefined;
  });
  const typography = tools.action(caption,'circle',anchor=>openTypography(anchor),{disabled:disabledTypography});
  const convert:Caption = ['文字转换','Convert text'];
  function conversion(source:Part[],action:string,unit?:string){
    const commands = source.filter(p=>p.end>p.start && !records(p.paragraph?.runs).some(r=>r.revision || r.contentControl || r.math || r.drawing))
      .map(p=>({...transform(p,action),...(unit?{unit}:{})}));
    if (commands.length) return changes(commands);
    return undefined;
  }
  const quick=(target:'traditional'|'simplified')=>tools.command(
    target==='traditional'?['简转繁','To traditional']:['繁转简','To simplified'],'languages',
    enabled && selected.length ? conversion(selected,target,'word') : undefined);
  const changeCase:Caption=['更改大小写','Change case'];
  const openConversion = (anchor:HTMLElement,chinese=false,letters=false)=>{
    const all = (blocks:Fields[]):Part[] => blocks.flatMap(block => block.type==='paragraph' ? [full(block)] :
      records(block.rows).flatMap(r=>records(r.cells).flatMap(c=>all(records(c.blocks)))));
    const title:Caption=letters?changeCase:chinese ? ['中文简繁转换','Chinese conversion'] : convert;
    const choices=opt(['traditional','简体转繁体','Traditional Chinese'],['simplified','繁体转简体','Simplified Chinese']);
    const letterModes=opt(['upper','全部大写','Uppercase'],['lower','全部小写','Lowercase'],['sentence','句首大写','Sentence case']);
    openWordSettings(tools,anchor,title,[{name:title,fields:[
      {key:'action',title:chinese?['转换方向','Direction']:['转换方式','Conversion'],value:letters?'upper':'traditional',options:chinese ? choices : letters?letterModes:
        [...choices,...letterModes,...opt(['fullWidth','半角转全角','Full width'],['halfWidth','全角转半角','Half width'])]},
      {key:'unit',title:['转换单位','Conversion unit'],value:chinese?'word':'default',
        visible:d=>d.action==='traditional'||d.action==='simplified',options:[
          ...(!chinese?opt(['default','标准转换','Standard']):[]),...opt(['character','按字转换','Characters'],['word','按词转换','Words'])]},
      {key:'scope',title:['范围','Scope'],value:selected.length?'selection':'paragraph',options:[
        ...(selected.length?opt(['selection','所选文字','Selection']):[]),...opt(['paragraph','当前段落','Paragraph'],['body','全文（正文及表格）','Body and tables'])]},
    ]}],d=>{
      const source = d.scope==='body'?all(body):d.scope==='selection'?selected:aligned.map(full);
      if (!d.action) return;
      return conversion(source,d.action,['traditional','simplified'].includes(d.action ?? '') && d.unit!=='default'?d.unit:undefined);
    },(node,d)=>{
      if(letters && d.action!=='sentence'){
        const text=(d.scope==='selection'?value:d.scope==='paragraph'?stringValue(first?.paragraph?.text):stringValue(body.find(p=>p.text)?.text)).slice(0,65);
        node.textContent=d.action==='upper'?text.toUpperCase():text.toLowerCase();
        return;
      }
      node.textContent = tools.label(['保留格式与超链接，跳过对象、域和修订内容。','Keep formatting and links. Skip objects, fields and revisions.']) +
      (chinese ? ' '+tools.label(['简繁异体字可能有多种写法。按词转换会参考本地词表，请复核人名和专名。',
        'Chinese characters may have multiple variants. Word conversion uses a local dictionary. Check proper names.']) : '') +
      (d.scope==='body' ? '' : ' ' + (d.scope==='paragraph'?stringValue(first?.paragraph?.text):value).slice(0,65))});
  };
  const conversions=tools.action(convert,'case-upper',anchor=>openConversion(anchor),{disabled:!enabled || !first?.paragraph});
  const toolsGroup=tools.label(['文字处理','Text tools']);
  wordMenuBranch(conversions,(section,activate)=>[
    {section,group:toolsGroup,label:tools.label(convert),run:()=>activate(conversions)},
    {section,label:tools.label(['更改大小写…','Change case…']),run:()=>openConversion(conversions,false,true)},
  ]);
  wordMenuBranch(typography,(section,activate)=>[
    {section,group:toolsGroup,label:tools.label(caption),run:()=>activate(typography)},
    {section,group:tools.label(caption),label:tools.label(['带圈字符…','Enclose characters…']),
      run:()=>openTypography(typography,'enclose',['带圈字符','Enclose characters'])},
    {section,group:tools.label(caption),label:tools.label(['合并字符…','Combine characters…']),
      run:()=>openTypography(typography,'combine',['合并字符','Combine characters'])},
  ]);

  const clean:Caption = ['段落整理','Clean up paragraphs'];
  const openCleanup = (anchor:HTMLElement,initial='line')=>{
    const options = opt(['line','换行转回车','Breaks to paragraphs'],['empty','删除空段','Delete empty paragraphs'],
      ['trim','删除段首空格','Trim leading spaces'],['indent','首行缩进两字符','Indent first line by two characters'],
      ['hang','悬挂对齐','Hanging indent'],['separate','空段分隔','Separate with blank paragraphs'],
      ['spaces','缩进转空格','Convert indent to spaces'],['join','段落重排','Join paragraphs'],
      ['blankStyle','转为空段分割风格','Separate unindented paragraphs'],
      ['insertEmpty','增加空段','Insert blank paragraphs'],['removeSpaces','删除空格','Remove spaces'],
      ['removeLines','删除换行符','Remove manual breaks']);
    // Preview and submit the same plan, including all skipped paragraph boundaries.
    type Operation = WordCommand<'word.transformText' | 'word.setParagraphFormat' | 'word.splitAtSelection' | 'word.editTextSelection' | 'word.joinParagraphs' | 'word.replaceFoundRanges'>;
    const plans = new Map<string,Operation[]>();
    const plan = (scope?:string,action?:string) => {
      const key = scope + '/' + action;
      const existing = plans.get(key);
      if (existing) return existing;
      const targets = scope==='body'?body:selectedBody;
      const ends=new Set(records(word.sections).slice(0,-1).map(section=>body[numeric(section.endBlockIndex)-1]?.id));
      const safe = (p?:Fields):p is Fields => !!p && !ends.has(p.id) && p.type==='paragraph' && !p.listType && !p.numberingId &&
        !/^(?:title|subtitle|heading[1-9])$/iu.test(stringValue(p.styleId)) && !(Number(p.outlineLevel)<9) && !p.sectionBreak && !p.sectionProperties && !p.pageBreakBefore &&
        !object(p.paragraphFormat).pageBreakBefore && !records(p.runs).some(r=>r.revision || r.reviewMarkers || r.ruby || r.field || r.drawing || r.math ||
          r.href || r.hyperlink || r.image || r.lastRenderedPageBreak || r.dynamicBlock || r.noteReference || r.contentControl || r.break && object(r.break).kind!=='line');
      const commands: Operation[] = [];
      const positions = new Map(body.map((p,index)=>[p, index]));
      for (let i=targets.length-1;i>=0;i--) {
        const p = targets[i];
        if (!safe(p)) continue;
        const paragraphId=stringValue(p.id);
        const text=stringValue(p.text), props=object(p.paragraphFormat);
        const size=numeric(records(p.runs)[0]?.fontSize)||11;
        const format = (paragraphFormat:Fields) => commands.push({kind:'word.setParagraphFormat' as const,paragraphId,paragraphFormat});
        const split = (at:number,end=at)=>commands.push({kind:'word.splitAtSelection' as const,paragraphId,startOffset:at,endOffset:end,newParagraphId:newWordParagraphId()});
        if (action==='removeSpaces' || action==='removeLines' || action==='join') {
          const pattern=action==='removeSpaces'?/[ \u3000]+/gu:/\n+/gu;
          const ranges=Array.from(text.matchAll(pattern),m=>({
            paragraphId,startOffset:m.index,endOffset:m.index+m[0].length,expected:m[0],
          }));
          if (ranges.length) commands.push({kind:'word.replaceFoundRanges' as const,ranges,replacement:''});
        }
        if (action==='insertEmpty' && text.trim()) split(text.length);
        if (action==='indent') format({firstLineIndent:size*2,firstLineChars:2});
        if (action==='hang') format({hangingIndent:size*2,hangingChars:2,leftIndent:size*2});
        if (action==='trim') {
          const count=/^[ \u3000]+/u.exec(text)?.[0].length;
          if (count) commands.push({kind:'word.editTextSelection' as const,paragraphId,startOffset:0,endOffset:count,text:''});
        }
        if (action==='empty' && !text.trim() && !/[\t\n]/u.test(text)) commands.push(transform(full(p),'removeEmpty'));
        if (action==='line') {
          for (let j=text.length-1;j>=0;j--) if (text[j]==='\n') split(j,j+1);
        }
        if (action==='spaces' && numeric(props.firstLineIndent)>0) {
          commands.push({kind:'word.editTextSelection' as const,paragraphId,startOffset:0,endOffset:0,text:'　'.repeat(Math.max(1,Math.round(numeric(props.firstLineIndent)/size)))});
          format({firstLineIndent:null});
        }
        if (action==='blankStyle' && numeric(props.firstLineIndent)>0) format({firstLineIndent:null});
        if (action!=='join' && action!=='separate' && action!=='blankStyle') continue;
        const next=targets[i+1];
        const index=positions.get(p);
        if (index===undefined || !safe(next) || body[index+1]!==next || !text.trim() || !stringValue(next.text).trim()) continue;
        if (action==='separate' || action==='blankStyle') split(text.length);
        if (action==='join' && p.styleId===next.styleId) commands.push({kind:'word.joinParagraphs' as const,paragraphId,nextParagraphId:stringValue(next.id)});
      }
      plans.set(key,commands);
      return commands;
    };
    openWordSettings(tools,anchor,clean,[{name:clean,fields:[
      {key:'action',title:['操作','Action'],value:initial,options},
      {key:'scope',title:['范围','Scope'],value:'target',options:opt(['target',aligned.length>1?'选中段落':'当前段落','Selected paragraphs'],['body','全文正文','Body paragraphs'])},
    ]}],d=>{
      const commands=plan(d.scope,d.action);
      if (!commands.length) throw new Error(tools.label(['当前范围无可整理的普通正文段落。','No eligible body paragraphs in this range.']));
      return changes(commands);
    },(node,d)=>{
      const operations=plan(d.scope,d.action);
      const count = new Set(operations.flatMap(op=>op.kind==='word.replaceFoundRanges'?op.ranges.map(r=>r.paragraphId):[op.paragraphId])).size;
      const breaks=operations.filter(op=>op.kind==='word.replaceFoundRanges')
        .reduce((total,op)=>total+op.ranges.reduce((n,r)=>n+stringValue(r.expected).length,0),0);
      const boundaries=operations.filter(op=>op.kind==='word.joinParagraphs'||op.kind==='word.splitAtSelection').length;
      const summary = d.action==='join' || d.action==='separate'
        ? tools.label([boundaries+' 处段落边界',boundaries+' paragraph boundaries'])+
          (breaks?tools.label([' · '+breaks+' 个换行符',' · '+breaks+' manual breaks']):'')
        : tools.label([count+' 段正文',count+' body paragraphs']);
      node.textContent=summary + ' · ' + tools.label(['跳过标题、列表、表格、分节段落、内容控件和对象。','Skip headings, lists, tables, section breaks, content controls and objects.']) + ' ' +
        tools.label(['indent','hang'].includes(d.action ?? '')?['更改段落属性','Paragraph formatting']:['更改文字或段落结构','Changes text or paragraph structure']);
    });
  };
  const cleanup=tools.action(clean,'list-restart',anchor=>openCleanup(anchor),{
    disabled:!enabled || !selectedBody.length,
  });
  const preset=(name:Caption,value:string)=>({label:tools.label(name),disabled:cleanup.disabled,
    run:()=>openCleanup(cleanup,value)});
  const thesis={label:tools.label(['论文排版','Thesis layout']),disabled:!enabled,
    run:()=>tools.app.act(async()=>openWordThesis(tools,cleanup,word,hold))};
  const paragraphItems=[
    thesis,
    preset(['段落重排','Reflow paragraphs'],'join'),
    preset(['文字悬挂对齐','Hanging indent'],'hang'),
    preset(['段落首行缩进2字符','Indent first line by two characters'],'indent'),
    {label:tools.label(['更多段落处理','More paragraph tools']),hoverOpen:true,disabled:cleanup.disabled,run:()=>{},children:[
      preset(['转为空段分割风格','Separate unindented paragraphs'],'blankStyle'),
      preset(['换行符转为回车','Convert line breaks to paragraphs'],'line'),
      preset(['段落首行缩进转为空格','Convert first-line indentation to spaces'],'spaces'),
      preset(['增加空段','Insert blank paragraphs'],'insertEmpty'),
    ]},
    {label:tools.label(['删除','Delete']),hoverOpen:true,disabled:cleanup.disabled,run:()=>{},children:[
      preset(['删除空段','Remove blank paragraphs'],'empty'),
      preset(['删除段首空格','Remove leading spaces'],'trim'),
      preset(['删除空格','Remove spaces'],'removeSpaces'),
      preset(['删除换行符','Remove manual breaks'],'removeLines'),
    ]},
  ];
  wordMenuBranch(cleanup,(section,activate)=>{
    const group=tools.label(['排版','Layout']);
    const rows:WordMenuEntry[]=[{section,group,label:tools.label(clean),run:()=>activate(cleanup)}];
    for(const item of paragraphItems){
      if('children' in item){
        for(const child of item.children)rows.push({...child,section,group,subgroup:item.label});
      }else rows.push({...item,section,group});
    }
    return rows;
  });
  return {group:tools.group(['文字处理','Text tools'],typography,tools.rows([conversions],[cleanup])),
    cleanup,paragraphItems,openTypography,disabledTypography,twoLines,quick,changeCase:(anchor:HTMLElement)=>openConversion(anchor,false,true),
    openConversion:(anchor:HTMLElement)=>openConversion(anchor,true)};
}
