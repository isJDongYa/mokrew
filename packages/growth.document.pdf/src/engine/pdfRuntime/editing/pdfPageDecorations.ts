import {readPdfDocumentContentStreamAst} from '../document/pdfDocumentContentAst.js';
import {pdfPageToUserTransform,pdfPageUserSpaceTransform,pdfPageViewportSize} from '../geometry/pdfPageGeometry.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Role='watermark'|'header'|'footer'|'page-number'|'bates';
type Group={role:Role;id:string;policy?:'sequence'|'fixed';start?:number;prefix?:string};
type Placement={decoration:Group;text:string;x:number;y:number;rotationDegrees?:number;fontSize?:number;opacity?:number;color?:number[]};
type RecordValue=Record<string,any>;
const subtypes={watermark:'Watermark',header:'Header',footer:'Footer','page-number':'Footer',bates:'Footer'};
const series=(g:Group)=>g.role+':'+g.id;
const transform=([a,b,c,d,e,f]:number[],x:number,y:number)=>[a!*x+c!*y+e!,b!*x+d!*y+f!] as const;

export function validatePdfDecoration(c:Placement) {
    const g=c.decoration;
    if (!g || typeof g!=='object'||typeof g.role!=='string'||!Object.hasOwn(subtypes,g.role)||typeof g.id!=='string'||
        !/^[A-Za-z0-9_-]{1,48}$/u.test(g.id)||!c.text||c.text.length>540||/[^\x20-\xff]/u.test(c.text))
        throw new Error('请指定有效的 PDF 页面装饰类型、组名和单行文字');
    if (g.policy!==undefined&&g.policy!=='sequence'&&g.policy!=='fixed') throw new Error('页面装饰更新策略无效');
    if (g.policy==='sequence'&&(g.role!=='page-number'||!Number.isSafeInteger(g.start)||g.start!<0||
        !Number.isSafeInteger(g.start!+1_000_000)||typeof g.prefix!=='string'||g.prefix.length>512||
        /[^\x20-\xff]/u.test(g.prefix)||!c.text.startsWith(g.prefix)||!/^\d+$/u.test(c.text.slice(g.prefix.length))))
        throw new Error('连续纸面编号需要前缀和有效起始值');
}
export function pdfDecorationMetadata(c:Placement) {
    const g=c.decoration;
    return {MokrewDecoration:pdfDict({V:1,Role:pdfName(g.role),Group:pdfName(g.id),
        Policy:pdfName(g.policy??'fixed'),...(g.policy==='sequence'?{Start:g.start,Prefix:g.prefix}:{})})};
}
export function pdfDecorationOperations(c:Placement,ops:unknown[]) {
    return [{operator:'BDC',operands:[pdfName('Artifact'),pdfDict({Type:pdfName('Pagination'),
        Subtype:pdfName(subtypes[c.decoration.role]),MokrewGroup:pdfName(c.decoration.id)})]},
        ...ops,{operator:'EMC',operands:[]}];
}

function contents(model:RecordValue,value:unknown) {
    const resolved=model.resolve(value);
    return Array.isArray(resolved)?resolved:value?[value]:[];
}

// Only an isolated, marked stream with the exact authored program is eligible
// for replacement. Never infer a target from a matching string or coordinates.
function authored(model:RecordValue,ref:any) {
    if (ref?.kind!=='ref')return;
    const stream=model.resolve(ref);
    const data=stream?.dict?.entries?.MokrewDecoration?.entries;
    if (data?.V!==1)return;
    const g:Group={role:data.Role?.value,id:data.Group?.value,policy:data.Policy?.value,
        ...(data.Policy?.value==='sequence'?{start:data.Start,prefix:data.Prefix}:{})};
    if (typeof g.role!=='string'||!Object.hasOwn(subtypes,g.role)||typeof g.id!=='string')return;
    const ast=readPdfDocumentContentStreamAst(model as any,stream,{ref});
    const nodes=ast.nodes as unknown as RecordValue[];
    const pattern=nodes.map(n=>n.operator).join(' ');
    const tag=nodes[0]?.operands?.[1]?.entries;
    if (ast.opaque||!/^BDC q (gs )?rg BT Tf Tm Tj ET Q EMC$/u.test(pattern)||
        nodes[0]?.operands?.[0]?.value!=='Artifact'||tag?.Type?.value!=='Pagination'||
        tag.Subtype?.value!==subtypes[g.role]||tag.MokrewGroup?.value!==g.id)return;
    const args=(op:string)=>nodes.find(n=>n.operator===op)?.operands;
    const [font,size]=args('Tf');
    const [a,b,,,x,y]=args('Tm');
    const text=args('Tj')[0],color=args('rg');
    if(typeof text!=='string'||!/^MokrewHelvetica\d*$/u.test(font?.value)||
        ![a,b,x,y,size,...color].every(Number.isFinite)||size<1e-6||size>14400||color.length!==3||
        color.some((n:number)=>n<0||n>1))return;
    const placement:Placement={decoration:g,text,x,y,fontSize:size,color,rotationDegrees:Math.atan2(b,a)*180/Math.PI};
    try{validatePdfDecoration(placement)}catch{return}
    return {placement,state:args('gs')?.[0]?.value,nodeId:ast.meta.nodeId};
}

export function readPdfPageDecorations(model:RecordValue,page:RecordValue) {
    return contents(model,page.dict.entries.Contents).flatMap(ref=>{
        const owned=authored(model,ref);
        if(!owned)return [];
        const {placement:p,state,nodeId}=owned;
        if(state){
            const resources=model.resolve(page.dict.entries.Resources)??page.resources;
            const states=model.resolve(resources?.entries?.ExtGState);
            const alpha=model.resolve(states?.entries?.[state])?.entries?.ca;
            if(!(alpha>0&&alpha<=1))return [];
            p.opacity=alpha;
        }
        return [{...p,source:'Mokrew',nodeId,ref:[ref.objectNumber,ref.generationNumber]}];
    });
}

export function replacePdfDecorations(model:RecordValue,entries:RecordValue,commands:Placement[]) {
    const groups=new Set<string>();
    for(const c of commands){
        if(!c.decoration)continue;
        const key=series(c.decoration);
        if(groups.has(key))throw new Error('同一页的装饰组不能重复写入');
        groups.add(key);
    }
    if(!groups.size)return;
    const kept=contents(model,entries.Contents).filter(ref=>{
        const existing=authored(model,ref);
        return !existing||!groups.has(series(existing.placement.decoration));
    });
    if(kept.length)entries.Contents=kept;
    else delete entries.Contents;
}

// Only whole-document folios opt into renumbering. Bates stamps and partial
// runs remain attached to the original sheets, independent of PageLabels.
export function reflowPdfFolios(model:RecordValue,original:RecordValue[],pages:RecordValue[],
    pending:Map<string,Placement[]>,pageKey:(page:RecordValue)=>string) {
    const plans=new Map<string,{sample:Placement;count:number;page:RecordValue}>();
    for (const page of original) {
        const found=new Set<string>();
        for (const p of readPdfPageDecorations(model,page)) {
            if(p.decoration.policy!=='sequence')continue;
            const key=series(p.decoration);
            if(found.has(key))throw new Error('连续纸面编号的分组不唯一');
            found.add(key);
            const plan=plans.get(key)??{sample:p,count:0,page};
            if(plan.sample.decoration.prefix!==p.decoration.prefix||plan.sample.decoration.start!==p.decoration.start)
                throw new Error('连续纸面编号策略不一致');
            plan.count++;plans.set(key,plan);
        }
    }
    for(const [key,{sample,count,page:source}] of plans){
        if(count!==original.length)continue;
        const g=sample.decoration;
        const [sx,sy]=transform(pdfPageUserSpaceTransform(source),sample.x,sample.y);
        const right=pdfPageViewportSize(source).width-sx;
        for(const [index,page] of pages.entries()){
            const id=pageKey(page),text=g.prefix!+String(g.start!+index);
            const list=pending.get(id)??[];
            if(list.some(c=>c.decoration&&series(c.decoration)===key))continue;
            const existing=readPdfPageDecorations(model,page).find(p=>series(p.decoration)===key);
            if(existing?.text===text)continue;
            const [x,y]=transform(pdfPageToUserTransform(page),pdfPageViewportSize(page).width-right,sy);
            const placement=existing??{...sample,x,y,fontSize:sample.fontSize!*(source.userUnit||1)/(page.userUnit||1),
                rotationDegrees:((sample.rotationDegrees??0)-(source.rotation||0)+(page.rotation||0))%360};
            list.push({...placement,text});
            pending.set(id,list);
        }
    }
}
