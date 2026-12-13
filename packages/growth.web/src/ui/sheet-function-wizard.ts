import { XLSX_FORMULA_FUNCTION_CATALOG, tokenizeXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { button, element, textButton } from './dom.js';

type Preview = {value?:string; error?:string; invalid?:boolean; pending?:string; volatile?:boolean};
type Options = {
  formula:string;
  category?:string;
  signal:AbortSignal;
  label:(zh:string,en:string)=>string;
  preview:(formula:string,args:string[],signal:AbortSignal)=>Promise<{args?:Preview[];result?:Preview}>;
  pick:(receive?: (range:string)=>void)=>void;
  done:(formula?:string)=>void;
};
const functions = [...XLSX_FORMULA_FUNCTION_CATALOG,
  {name:'TEXT',category:'text',minimumArguments:2,maximumArguments:2,summary:'Format a value as text'}];
export const names:Record<string,string[]> = {
  MAXIFS:['最大所在区域'], MINIFS:['最小所在区域'], SUMIFS:['求和区域'], AVERAGEIFS:['平均区域'],
  SUMIF:['区域','条件','求和区域'],COUNTIF:['区域','条件'],AVERAGEIF:['区域','条件','平均区域'],
  AGGREGATE:['函数编号','选项','引用或数组','引用或 k'], TAKE:['数组','行数','列数'],
  IF:['逻辑表达式','为真时的值','为假时的值'],IFERROR:['值','出错时的值'],RMB:['金额','小数位数'],
  TEXT:['数值','格式代码'],ROUND:['数值','小数位数'],VLOOKUP:['查找值','数据表','列序号','匹配方式'],
  XLOOKUP:['查找值','查找数组','返回数组','未找到时','匹配模式','搜索模式'],
};
const descriptions:Record<string,string> = {
  MAXIFS:'返回满足所有条件的最大值',MINIFS:'返回满足所有条件的最小值',SUMIF:'根据一个条件求和',
  SUMIFS:'根据多个条件求和',AVERAGEIFS:'计算满足所有条件的平均值',COUNTIFS:'统计满足所有条件的单元格数',
  SUM:'求和',AVERAGE:'平均值',COUNT:'统计数字个数',IF:'根据条件返回不同的值',IFERROR:'在公式出错时返回指定值',
  AGGREGATE:'按选项忽略错误、隐藏行或小计并汇总',TAKE:'取数组开头或末尾的行列',VSTACK:'纵向合并数组',
  RMB:'将金额转为人民币文本',TEXT:'按格式将数值转为文本',
};

// Only expand a single outer call. Keep nested calls, structured references and literals intact.
function outerCall(source:string) {
  if (!source.startsWith('=')) return;
  try {
    const tokens=tokenizeXlsxFormula(source);
    if (tokens[0]?.type!=='identifier' || tokens[1]?.value!=='(') return;
    const args:string[]=[];
    let start=tokens[1].end, depth=0;
    for (const token of tokens.slice(2)) {
      if (token.type!=='operator') continue;
      if (token.value===')' && !depth) {
        if (source.slice(token.end).trim()) return;
        if (args.length || source.slice(start,token.start).trim()) args.push(source.slice(start,token.start).trim());
        return {name:tokens[0].value,args};
      }
      if (token.value==='(' || token.value==='{') depth++;
      if (token.value===')' || token.value==='}') depth--;
      if (token.value===',' && !depth) {
        args.push(source.slice(start,token.start).trim());
        start=token.end;
      }
    }
  } catch { return }
}

export function openSheetFunctionWizard(options:Options) {
  const {label,signal}=options;
  const dialog=element('dialog','pdf-scan-preview sheet-function-wizard');
  const header=element('header'), title=element('strong'), body=element('section','sheet-function-body');
  const footer=element('footer'), result=element('output','sheet-function-result');
  const events=new AbortController();
  let timer:number|undefined, request:AbortController|undefined, endPick:((cancel:boolean)=>void)|undefined;
  let accept:(()=>void)|undefined;
  function stopPreview() {
    clearTimeout(timer);
    request?.abort();
  }
  function remove() {
    stopPreview();
    events.abort();
    signal.removeEventListener('abort',remove);
    dialog.remove();
  }
  function close(formula?:string) {
    remove();
    options.done(formula);
  }
  const ok=textButton(label('确定','OK'),()=>accept?.(),'check','primary');
  const cancel=()=>endPick ? endPick(true) : close();
  header.append(title,button(label('关闭','Close'),cancel,'x'));
  footer.append(result,textButton(label('取消','Cancel'),cancel,'x'),ok);
  dialog.append(header,body,footer);
  signal.addEventListener('abort',remove,{once:true});
  dialog.addEventListener('cancel',event=>{event.preventDefault();cancel()});
  window.addEventListener('keydown',event=>{
    if (event.isComposing) return;
    if (endPick && (event.key==='Escape' || event.key==='Enter')) {
      event.preventDefault();
      event.stopImmediatePropagation();
      endPick(event.key==='Escape');
    } else if (dialog.contains(event.target as Node) && event.key==='Enter' && !(event.target instanceof HTMLButtonElement)) {
      event.preventDefault();
      if (!ok.disabled) accept?.();
    }
  },{capture:true,signal:events.signal});
  document.body.append(dialog);
  dialog.showModal();
  function heading(caption:string) {
    title.textContent=caption;
    dialog.setAttribute('aria-label',caption);
  }

  function search() {
    heading(label('插入函数','Insert function'));
    const query=element('input','sheet-function-search');
    query.placeholder=label('搜索函数名称或用途','Find a function by name or purpose');
    query.setAttribute('aria-label',query.placeholder);
    const category=element('select','sheet-function-category');
    category.setAttribute('aria-label',label('函数类别','Category'));
    category.add(new Option(label('全部函数','All functions'),''));
    for (const id of new Set(functions.map(fn=>fn.category))) {
      const labels:Record<string,string>={math:'数学',statistical:'统计',statistics:'统计',logical:'逻辑',date:'日期与时间',text:'文本',lookup:'查找与引用',financial:'财务',engineering:'工程',information:'信息',database:'数据库',compatibility:'兼容性'};
      category.add(new Option(label(labels[id]??id,id),id));
    }
    category.value=options.category??'';
    const matches=element('select','sheet-function-matches');
    matches.size=9;
    matches.setAttribute('aria-label',label('选择函数','Select function'));
    const hint=element('p','sheet-function-help');
    function describe() {
      const fn=functions.find(f=>f.name===matches.value);
      ok.disabled=!fn;
      const parameters=fn?names[fn.name]??Array.from({length:Math.min(4,fn.maximumArguments)},(_,i)=>label('参数','Argument ')+(i+1)):[];
      hint.textContent=fn?fn.name+'('+parameters.map((value,i)=>i<fn.minimumArguments?value:'['+value+']').join(', ')+
        (fn.maximumArguments>parameters.length?', …':'')+') · '+label(descriptions[fn.name] ?? fn.summary,fn.summary):label('未找到匹配的函数','No matches');
    }
    function filter() {
      const term=query.value.trim().toUpperCase();
      matches.replaceChildren();
      for (const fn of functions) {
        if (category.value && category.value!==fn.category) continue;
        const purpose=descriptions[fn.name] ?? '';
        if (![fn.name,fn.summary.toUpperCase(),purpose].some(s=>s.includes(term))) continue;
        matches.append(new Option([fn.name,label(purpose,fn.summary)].filter(Boolean).join('   ·   '),fn.name));
      }
      matches.value=[...matches.options].find(o=>o.value===(term || 'SUM'))?.value ?? matches.options[0]?.value ?? '';
      describe();
    }
    matches.onchange=describe;
    matches.ondblclick=()=>{if (!ok.disabled) accept?.()};
    query.oninput=filter;
    category.onchange=filter;
    body.replaceChildren(category,query,matches,hint);
    accept=()=>edit(matches.value,[]);
    filter();
    query.focus();
  }
  function edit(name:string,initial:string[]) {
    const id=name.toUpperCase(), spec=functions.find(f=>f.name===id);
    const paired=['MAXIFS','MINIFS','SUMIFS','AVERAGEIFS','COUNTIFS'].includes(id);
    const required=spec?.minimumArguments ?? initial.length;
    const limit=spec?.maximumArguments ?? Math.max(1,initial.length);
    heading(label('函数参数','Function arguments')+'  ·  '+name);
    const list=element('div','sheet-function-list'),help=element('p','sheet-function-help');
    const expression=element('code','sheet-function-expression');
    const inputs:HTMLInputElement[]=[], outputs:HTMLOutputElement[]=[];
    body.replaceChildren(list,help,expression);
    function trial() {
      stopPreview();
      ok.disabled=true;
      const args=inputs.map(input=>{
        const raw=input.value.trim();
        if (input.dataset.criterion && /^[\p{L}][\p{L} _-]*$/u.test(raw) && !/^(true|false)$/iu.test(raw)) return '"'+raw+'"';
        return raw;
      });
      while (args.length>required && !args.at(-1)) args.pop();
      const formula='='+name+'('+args.join(',')+')';
      expression.textContent=formula;
      result.textContent=label('正在试算…','Calculating…');
      result.dataset.state='busy';
      inputs.forEach((input,i)=>{ input.removeAttribute('aria-invalid'); outputs[i]!.textContent='' });
      const current=new AbortController();
      request=current;
      timer=window.setTimeout(async()=>{
        try {
          const data=await options.preview(formula,args,current.signal);
          if (current.signal.aborted) return;
          let bad=false;
          inputs.forEach((input,i)=>{
            const item=data.args?.[i];
            const missing=(!args[i] && (i<required || paired && i<args.length+(args.length-required)%2));
            const invalid=missing || item?.invalid;
            const warning=missing ? label('请填写参数','Required') : item?.invalid ? label('表达式不完整或有误','Invalid expression')
              : item?.pending ? item.volatile ? label('确认时计算','On commit') : label('未计算 · ','Unavailable · ')+item.pending : '';
            if (invalid) {bad=true;input.setAttribute('aria-invalid','true')}
            const out=outputs[i]!;
            out.title=out.textContent=warning || item?.value || '';
          });
          const value=data.result;
          ok.disabled=bad || !value || !!value.invalid || !!value.pending && !value.volatile;
          result.dataset.state=ok.disabled || value?.error ? 'warning':'ready';
          result.textContent=bad || !value || value.invalid ? label('请检查公式与标记的参数','Check the formula and highlighted arguments')
            : value.pending ? value.volatile ? label('易变函数将在确认时计算','Volatile function evaluated on commit')
              : label('本机暂时无法计算 · ','Unavailable locally · ')+value.pending
            : label('公式结果  =  ','Result  =  ')+value.value;
          accept=()=>{if (!ok.disabled) close(formula)};
        } catch {
          if (!current.signal.aborted) {
            result.dataset.state='warning';
            result.textContent=label('无法试算，请检查参数后再试','Cannot preview. Check the arguments and try again.');
          }
        }
      },90);
    }
    function append() {
      const index=inputs.length, row=element('div','sheet-function-row');
      const offset=index-(id==='COUNTIFS'?0:1);
      const criteria=paired && offset>=0;
      const isCondition=criteria && offset%2===1 || ['SUMIF','AVERAGEIF','COUNTIF'].includes(id) && index===1;
      const number=Math.floor(offset/2)+1;
      const caption=criteria ? (isCondition?label('条件','Criteria '):label('区域','Range '))+number :
        label(names[id]?.[index] ?? '参数'+(index+1),'Argument '+(index+1));
      const field=element('input');
      field.value=initial[index] ?? '';
      field.setAttribute('aria-label',caption);
      if (isCondition) field.dataset.criterion='true';
      field.required=index<required;
      field.spellcheck=false;
      field.autocomplete='off';
      field.oninput=trial;
      field.onfocus=()=>{
        row.scrollIntoView({block:'nearest'});
        help.textContent=caption+' · '+(isCondition ? label('输入数字、单元格或带引号的条件，例如 "<19"。','Enter a number, cell or quoted condition such as "<19".')
          : criteria ? label('按对应条件筛选此区域，行列数应与计算区域相同。','Test this range against the paired criterion. Match the source dimensions.')
          : label(descriptions[id] ?? spec?.summary ?? '输入值或引用',spec?.summary ?? 'Enter a value or reference'));
      };
      field.onkeydown=event=>{
        if (event.key!=='Tab' || event.shiftKey || index!==inputs.length-1 || inputs.length>=limit || !field.value.trim()) return;
        event.preventDefault();
        append();
        if (paired && inputs.length<limit) append();
        inputs[index+1]?.focus();
      };
      const out=element('output');
      const chooser=button(label('选取区域','Pick range')+' · '+caption,()=>{
        if (endPick) {endPick(false);return}
        stopPreview();
        const previous=field.value, start=field.selectionStart, end=field.selectionEnd;
        dialog.close();
        row.classList.add('is-picking');
        dialog.classList.add('is-picking');
        dialog.show();
        field.focus();
        field.select();
        options.pick(range=>{field.value=range});
        endPick=cancelled=>{
          endPick=undefined;
          options.pick();
          if (cancelled) field.value=previous;
          dialog.close();
          dialog.classList.remove('is-picking');
          row.classList.remove('is-picking');
          dialog.showModal();
          field.focus();
          if (cancelled) field.setSelectionRange(start,end);
          else field.setSelectionRange(field.value.length,field.value.length);
          trial();
        };
      },'locate','sheet-function-pick');
      const labelNode=element('label','',caption+(index<required?' *':label('（选填）',' (optional)')));
      labelNode.append(field);
      inputs.push(field);
      outputs.push(out);
      row.append(labelNode,chooser,out);
      list.append(row);
    }
    const count=Math.max(initial.length,paired?required:Math.min(limit,limit<=6 ? limit : Math.max(required,2)));
    while (inputs.length<count) append();
    inputs[0]?.focus();
    trial();
  }
  const existing=outerCall(options.formula);
  if (existing) edit(existing.name,existing.args);
  else search();
}
