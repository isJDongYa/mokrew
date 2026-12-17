type Member={kind:string;value?:string|number};
type Group={field:number;unit:'selection'|'range';name?:string;members?:string[];interval?:number;start?:number;end?:number};
export function planMemberGroup(settings:Group,records:Member[][]){
  const {field,unit}=settings;
  const raw=records.map(row=>row[field]);
  if(raw.length===0||raw.some(item=>!item||!['text','number'].includes(item.kind)))throw Error('选区包含空白或不支持的分组值。');
  const lookup=new Map<string,string>();
  const labels:string[]=[];
  let start:number|undefined,end:number|undefined;
  if(unit==='range'){
    if(raw.some(v=>v?.kind!=='number'))throw Error('该字段包含非数值。');
    const numbers=raw.map(v=>Number(v?.value)),interval=Number(settings.interval);
    start=settings.start??Math.min(...numbers);
    end=settings.end??Math.max(...numbers);
    if(!(interval>0&&Number.isFinite(interval))||end<start||!Number.isFinite(start+end)||(end-start)/interval>999)
      throw Error('请输入有效步长，最多支持 1000 个数值组。');
    for(let i=0;i<=Math.floor((end-start)/interval);i++){
      const low=start+i*interval;
      labels.push(String(Number(low.toPrecision(12)))+' – '+Number((low+interval).toPrecision(12)));
    }
    for(const n of numbers){
      const index=Math.floor((n-start)/interval);
      if(index<0||!labels[index])throw Error('新值超出分组边界，请先取消分组。');
      lookup.set(String(n),labels[index]!);
    }
  }else{
    const name=settings.name?.trim(),members=settings.members;
    if(!name||name.length>80||!Array.isArray(members)||new Set(members).size<2)throw Error('请选择至少两个不同的行标签并输入组名。');
    const values=new Set(raw.map(m=>String(m?.value)));
    if(values.has(name)||members.some(m=>!values.has(m)))throw Error('组名重复或分组项不存在。');
    for(const key of values){
      const shown=members.includes(key)?name:key;
      lookup.set(key,shown);
      if(!labels.includes(shown))labels.push(shown);
    }
  }
  const label=(m:Member)=>({kind:'text',value:lookup.get(String(m.value))!});
  return {...settings,start,end,labels,label,position:(m:Member)=>labels.indexOf(String(m.value))};
}
