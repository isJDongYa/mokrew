import { tokenizeXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { categories, functions, functionHint, functionName, parameterName, recentFunctions, rememberFunction, signatures } from './sheet-function-catalog.js';
import { button, element, textButton } from './dom.js';

type Preview = {value?:string; error?:string; invalid?:boolean; pending?:string; volatile?:boolean};
type Options = {
  formula:string;
  category?:string;
  initialName?:string;
  range?:string;
  signal:AbortSignal;
  label:(zh:string,en:string)=>string;
  preview:(formula:string,args:string[],signal:AbortSignal)=>Promise<{args?:Preview[];result?:Preview}>;
  pick:(receive?: (range:string)=>void)=>void;
  done:(formula?:string)=>void;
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
    const recent=recentFunctions();
    category.add(new Option(label('最近使用','Recently used'),'recent'));
    for (const [id,title] of Object.entries(categories)) category.add(new Option(label(title,id),id));
    category.value=options.category??'';
    const matches=element('select','sheet-function-matches');
    matches.size=9;
    matches.setAttribute('aria-label',label('选择函数','Select function'));
    const hint=element('p','sheet-function-help');
    function describe() {
      const fn=functions.find(f=>f.name===matches.value);
      ok.disabled=!fn;
      const parameters=fn?.fields??[];
      hint.textContent=fn?fn.name+'('+parameters.map((value,i)=>i<fn.minimumArguments?value:'['+value+']').join(', ')+
        (fn.maximumArguments>parameters.length?', …':'')+') · '+functionHint(fn,label)+(signatures[fn.name]?' · '+signatures[fn.name]:''):label('未找到匹配的函数','No matches');
    }
    function filter() {
      const term=functionName(query.value.trim());
      matches.replaceChildren();
      const score=(name:string)=>name===term?0:name.startsWith(term)?1:name.includes(term)?2:3;
      const choices=functions.filter(fn=>{
        if (category.value==='recent' ? !recent.includes(fn.name) : category.value && category.value!==fn.category) return false;
        return [fn.name,fn.summary,fn.purpose,categories[fn.category],fn.category].some(s=>s?.toUpperCase().includes(term));
      });
      choices.sort((a,b)=>score(a.name)-score(b.name) || (category.value==='recent'?recent.indexOf(a.name)-recent.indexOf(b.name):0));
      for (const fn of choices) matches.append(new Option(fn.name+'   ·   '+functionHint(fn,label),fn.name));
      matches.value=[...matches.options].find(o=>o.value===(term || (!category.value?'SUM':'')))?.value ?? matches.options[0]?.value ?? '';
      describe();
    }
    matches.onchange=describe;
    matches.ondblclick=()=>{if (!ok.disabled) accept?.()};
    query.oninput=filter;
    query.onkeydown=event=>{
      if (event.isComposing || !matches.length || !['ArrowUp','ArrowDown'].includes(event.key)) return;
      event.preventDefault();
      matches.focus();
      matches.selectedIndex=Math.max(0,Math.min(matches.length-1,matches.selectedIndex+(event.key==='ArrowDown'?1:-1)));
      describe();
    };
    category.onchange=filter;
    body.replaceChildren(category,query,matches,hint);
    accept=()=>edit(matches.value,[]);
    filter();
    query.focus();
  }
  function edit(name:string,initial:string[]) {
    const id=functionName(name), spec=functions.find(f=>f.name===id);
    const paired=['MAXIFS','MINIFS','SUMIFS','AVERAGEIFS','COUNTIFS'].includes(id);
    const existingFormula=options.formula;
    const required=spec?.minimumArguments ?? initial.length;
    const limit=spec?.maximumArguments ?? Math.max(1,initial.length);
    const preset=dialog.querySelector<HTMLSelectElement>('.sheet-template-choices');
    heading((preset?.getAttribute('aria-label')??label('函数参数','Function arguments'))+'  ·  '+name);
    if (preset) preset.value=id;
    const list=element('div','sheet-function-list'),help=element('p','sheet-function-help');
    const expression=element('code','sheet-function-expression');
    const inputs:HTMLInputElement[]=[], outputs:HTMLOutputElement[]=[];
    body.replaceChildren(list,help,expression);
    function trial() {
      stopPreview();
      ok.disabled=true;
      const args=inputs.map((input,i)=>{
        const raw=input.value.trim();
        if (existingFormula && raw===initial[i]) return raw;
        if (input.dataset.criterion && /^[\p{L}][\p{L} _-]*$/u.test(raw) && !/^(true|false)$/iu.test(raw)) return '"'+raw+'"';
        return raw;
      });
      const preserve=existingFormula ? initial.length : required;
      while (args.length>preserve && !args.at(-1)) args.pop();
      const unchanged=!!existingFormula && initial.length===args.length && args.every((v,i)=>v===initial[i]);
      const formula=unchanged ? existingFormula : '='+name+'('+args.join(',')+')';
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
            const omitted=id==='IF' && i===1 && args.length===3 || ['REDUCE','SCAN'].includes(id) && i===0;
            const missing=(!omitted && !args[i] && (i<required || paired && i<args.length+(args.length-required)%2));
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
          accept=()=>{
            if (ok.disabled) return;
            rememberFunction(id);
            close(unchanged?undefined:formula);
          };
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
        label(parameterName(id,index) ?? '参数'+(index+1),'Argument '+(index+1));
      const field=element('input');
      field.value=initial[index] ?? '';
      field.setAttribute('aria-label',caption);
      if (isCondition) field.dataset.criterion='true';
      field.required=index<required && !(index===0 && ['REDUCE','SCAN'].includes(id));
      field.spellcheck=false;
      field.autocomplete='off';
      field.oninput=trial;
      field.onfocus=()=>{
        row.scrollIntoView({block:'nearest'});
        help.textContent=caption+' · '+(isCondition ? label('输入数字、单元格或带引号的条件，例如 "<19"。','Enter a number, cell or quoted condition such as "<19".')
          : criteria ? label('按对应条件筛选此区域，行列数应与计算区域相同。','Test this range against the paired criterion. Match the source dimensions.')
          : spec ? functionHint(spec,label) : label('输入值或引用','Enter a value or reference'));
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
      const labelNode=element('label','',caption+(field.required?' *':label('（选填）',' (optional)')));
      labelNode.append(field);
      inputs.push(field);
      outputs.push(out);
      row.append(labelNode,chooser,out);
      list.append(row);
    }
    const count=Math.max(initial.length,spec?.fields.length??Math.min(limit,2));
    while (inputs.length<count) append();
    inputs[0]?.focus();
    trial();
  }
  if (options.category==='conditional' || options.category==='templates') {
    const stats=options.category==='conditional';
    dialog.classList.add('sheet-template-pane');
    const choices=element('select','sheet-template-choices');
    const caption=label(stats?'条件统计':'便捷公式',stats?'Conditional summary':'Formula templates');
    choices.setAttribute('aria-label',caption);
    const templates=stats?['COUNTIF','SUMIF','AVERAGEIF','COUNTIFS','SUMIFS','AVERAGEIFS','MAXIFS','MINIFS']:
      ['SUMIF','COUNTIF','AVERAGEIF','IF','VLOOKUP','XLOOKUP','RANK.EQ','TEXT','ROUND','LARGE','FILTER','UNIQUE','SORT','TEXTJOIN','COUNTBLANK'];
    for (const id of templates) {
      const spec=functions.find(fn=>fn.name===id)!;
      choices.add(new Option(id+' · '+functionHint(spec,label),id));
    }
    choices.onchange=()=>{
      const previous=listValues();
      const id=choices.value;
      edit(id,stats ? previous.slice(0,2) : []);
    };
    function listValues() { return Array.from(body.querySelectorAll('input'),i=>i.value) }
    header.after(choices);
  }
  const existing=outerCall(options.formula);
  if (options.initialName) edit(options.initialName,options.range?[options.range]:[]);
  else if (existing) edit(existing.name,existing.args);
  else search();
}
