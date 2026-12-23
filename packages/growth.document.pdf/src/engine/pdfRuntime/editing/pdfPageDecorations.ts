import type { PdfPageModel } from '../pdfTypes.js';
import {readPdfDocumentContentStreamAst} from '../document/pdfDocumentContentAst.js';
import {parsePdfToUnicodeCMap} from '../font/pdfToUnicodeCmap.js';
import {pdfSystemGlyphs} from '../font/pdfSystemGlyphs.js';
import {pdfHelveticaWinAnsiWidths} from '../font/pdfFontMetrics.js';
import {pdfPredefinedEncodingNames} from '../font/pdfStandardEncodingTables.js';
import {pdfPageToUserTransform,pdfPageUserSpaceTransform,pdfPageViewportSize} from '../geometry/pdfPageGeometry.js';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Role='watermark'|'header'|'footer'|'page-number'|'bates';
type Grid=[number,number,number,number];
type Group={role:Role;face?:string;grid?:Grid;id:string;policy?:'sequence'|'fixed';start?:number;prefix?:string};
type Placement={decoration:Group;text:string;x:number;y:number;rotationDegrees?:number;fontSize?:number;opacity?:number;color?:number[]};
export type AppendedText = Omit<Placement,'decoration'> & {
    decoration?: Group;
    boxWidth?: number;
    boxHeight?: number;
    watermarkGlyphs?: ReturnType<typeof pdfSystemGlyphs>;
};
type RecordValue=Record<string,any>;
const subtypes={watermark:'Watermark',header:'Header',footer:'Footer','page-number':'Footer',bates:'Footer'};
const series=(g:Group)=>g.role+':'+g.id;
const transform=([a,b,c,d,e,f]:number[],x:number,y:number)=>[a!*x+c!*y+e!,b!*x+d!*y+f!] as const;

// A tiled mark is a single identified stream. Every copy uses the first
// show operation and an exact translation, with no per-tile font resources.
function tileOffsets(grid?:Grid) {
    const offsets:(readonly [number,number])[]=[[0,0]];
    if(!grid)return offsets;
    const [across,down,dx,dy]=grid;
    for(let y=-down;y<=down;y++)for(let x=-across;x<=across;x++){
        if(x||y)offsets.push([x*dx,y*dy] as const);
    }
    return offsets;
}
function validGrid(grid:unknown):grid is Grid {
    if(!Array.isArray(grid)||grid.length!==4)return false;
    const [across,down,dx,dy]=grid;
    return [across,down].every(n=>Number.isSafeInteger(n)&&n>=0)&&
        (2*across+1)*(2*down+1)<=225&&[dx,dy].every(n=>Number.isFinite(n)&&n>0&&n<=14400);
}
export function validatePdfDecoration(c:AppendedText) {
    const g=c.decoration;
    if (!g || typeof g!=='object'||typeof g.role!=='string'||!Object.hasOwn(subtypes,g.role)||typeof g.id!=='string'||
        !/^[A-Za-z0-9_-]{1,48}$/u.test(g.id)||typeof c.text!=='string'||!c.text||c.text.length>540||
        (g.role==='watermark'
            ? !c.text.trim()||/[\p{Control}\p{Surrogate}\p{Bidi_Control}\p{Zl}\p{Zp}]/u.test(c.text)||new Set(c.text).size>255
            : /[^\x20-\xff]/u.test(c.text)))
        throw new Error('请指定有效的 PDF 页面装饰类型、组名和单行文字');
    if(g.face!==undefined&&(g.role!=='watermark'||!['Helvetica','Times-Roman','Courier','SimSun'].includes(g.face)))
        throw new Error('请选择支持的文字水印字体。');
    if(g.grid!==undefined&&(g.role!=='watermark'||!validGrid(g.grid)))
        throw new Error('请增大水印间距，每页最多支持 225 个平铺位置。');
    if (g.policy!==undefined&&g.policy!=='sequence'&&g.policy!=='fixed') throw new Error('页面装饰更新策略无效');
    if (g.policy==='sequence'&&(g.role!=='page-number'||!Number.isSafeInteger(g.start)||g.start!<0||
        !Number.isSafeInteger(g.start!+1_000_000)||typeof g.prefix!=='string'||g.prefix.length>512||
        /[^\x20-\xff]/u.test(g.prefix)||!c.text.startsWith(g.prefix)||!/^\d+$/u.test(c.text.slice(g.prefix.length))))
        throw new Error('连续纸面编号需要前缀和有效起始值');
}
export function pdfDecorationMetadata(g:Group) {
    return {MokrewDecoration:pdfDict({V:1,Role:pdfName(g.role),Group:pdfName(g.id),
        ...(g.face?{Face:pdfName(g.face)}:{}),...(g.grid?{Grid:g.grid}:{}),
        Policy:pdfName(g.policy??'fixed'),...(g.policy==='sequence'?{Start:g.start,Prefix:g.prefix}:{})})};
}
export function pdfDecorationOperations(group:Group, ops: ReturnType<typeof import('./pdfTextAppearanceEditing.js').pdfAppendedTextOperations>) {
    if(group.grid){
        const operators=ops;
        const index=operators.findIndex(op=>op.operator==='Tm');
        const tm=operators[index],show=operators[index+1];
        if (!tm || !show) throw new Error('Missing text matrix or glyph sequence in a tiled PDF decoration');
        const [a,b,u,v,x,y]=tm.operands;
        if (typeof x !== 'number' || typeof y !== 'number' || typeof a !== 'number' ||
            typeof b !== 'number' || typeof u !== 'number' || typeof v !== 'number')
            throw new Error('Invalid text matrix for a tiled PDF decoration');
        const tiles=tileOffsets(group.grid).slice(1).flatMap(([dx,dy])=>[
            {operator:'Tm',operands:[a,b,u,v,x+dx,y+dy]},
            {operator:'Tj',operands:[...show.operands]},
        ]);
        ops=[...ops.slice(0,index+2),...tiles,...ops.slice(index+2)];
    }
    return [{operator:'BDC',operands:[pdfName('Artifact'),pdfDict({Type:pdfName('Pagination'),
        Subtype:pdfName(subtypes[group.role]),MokrewGroup:pdfName(group.id)})]},
        ...ops,{operator:'EMC',operands:[]}];
}

function contents(model:RecordValue,value:unknown) {
    const resolved=model.resolve(value);
    return Array.isArray(resolved)?resolved:value?[value]:[];
}

// Only an isolated, marked stream with the exact authored program is eligible
// for replacement. Never infer a target from a matching string or coordinates.
function authored(model:RecordValue,ref:any,page:RecordValue) {
    if (ref?.kind!=='ref')return;
    const stream=model.resolve(ref);
    const data=stream?.dict?.entries?.MokrewDecoration?.entries;
    if (data?.V!==1)return;
    if(data.Grid!==undefined&&!validGrid(data.Grid))return;
    if(data.Face!==undefined&&data.Face?.kind!=='name')return;
    const g:Group={...(data.Face?{face:data.Face.value}:{}),...(data.Grid?{grid:data.Grid}:{}),role:data.Role?.value,id:data.Group?.value,policy:data.Policy?.value,
        ...(data.Policy?.value==='sequence'?{start:data.Start,prefix:data.Prefix}:{})};
    if (typeof g.role!=='string'||!Object.hasOwn(subtypes,g.role)||typeof g.id!=='string')return;
    const ast=readPdfDocumentContentStreamAst(model as any,stream,{ref});
    const nodes=ast.nodes as unknown as RecordValue[];
    const offsets=tileOffsets(g.grid);
    const pattern=nodes.map(n=>n.operator).join(' ');
    const tag=nodes[0]?.operands?.[1]?.entries;
    if (ast.opaque||pattern!=='BDC q '+(nodes[2]?.operator==='gs'?'gs ':'')+'rg BT Tf '+'Tm Tj '.repeat(offsets.length)+'ET Q EMC'||
        nodes[0]?.operands?.[0]?.value!=='Artifact'||tag?.Type?.value!=='Pagination'||
        tag.Subtype?.value!==subtypes[g.role]||tag.MokrewGroup?.value!==g.id)return;
    const args=(op:string)=>nodes.find(n=>n.operator===op)?.operands;
    const [font,size]=args('Tf');
    const [a,b,u,v,x,y]=args('Tm');
    const encoded=args('Tj')[0],color=args('rg');
    if(typeof encoded!=='string'||encoded.length>540||
        ![a,b,x,y,size,...color].every(Number.isFinite)||size<1e-6||size>14400||color.length!==3||
        color.some((n:number)=>n<0||n>1))return;
    const first=nodes.findIndex(node=>node.operator==='Tm');
    for(const [i,[dx,dy]] of offsets.entries()){
        const tm=nodes[first+i*2]?.operands,show=nodes[first+i*2+1]?.operands;
        if(tm?.length!==6||show?.length!==1||show[0]!==encoded||
            [a,b,u,v,x+dx,y+dy].some((n,k)=>!Number.isFinite(tm[k])||Math.abs(n-tm[k])>.001))return;
    }
    let text=encoded;
    if(g.role==='watermark'&&/^MokrewWatermark\d+$/u.test(font?.value)){
        const resources=model.resolve(page.dict.entries.Resources)??page.resources;
        const fonts=model.resolve(resources?.entries?.Font);
        const face=model.resolve(fonts?.entries?.[font.value])?.entries;
        if(face?.Subtype?.value!=='Type3'||face.Name?.value!==font.value||face.FirstChar!==1)return;
        try{
            const map=parsePdfToUnicodeCMap(model.resolve(face.ToUnicode),model.objects);
            if(!map||map.maxCodeBytes!==1)return;
            text='';
            for(const byte of encoded){
                const code=byte.charCodeAt(0);
                const key=code.toString(16).padStart(2,'0').toUpperCase();
                const char=map.get(key);
                if(!code||code>face.LastChar||map.conflict(key)||!char||[...char].length!==1)return;
                text+=char;
            }
        }catch{return}
    }else if(!/^MokrewHelvetica\d*$/u.test(font?.value))return;
    const placement:Placement={decoration:g,text,x,y,fontSize:size,color,rotationDegrees:Math.atan2(b,a)*180/Math.PI};
    try{validatePdfDecoration(placement)}catch{return}
    return {placement,state:args('gs')?.[0]?.value,nodeId:ast.meta.nodeId};
}

export function readPdfPageDecorations(model:RecordValue,page:RecordValue) {
    return contents(model,page.dict.entries.Contents).flatMap(ref=>{
        const owned=authored(model,ref,page);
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

type DecorationSelection={kind:string;role?:Role;groupId:string;nodeId:string};
function decorationRole(role:unknown):Role {
    if(typeof role!=='string'||!Object.hasOwn(subtypes,role))throw new Error('请选择可识别的页面装饰类型。');
    return role as Role;
}

export function pdfDecorationTargets(model:RecordValue, requested:unknown, signal?:AbortSignal) {
    const role=decorationRole(requested);
    const targets:{pageNumber:number;groupId:string;nodeId:string;text:string;style?:RecordValue}[]=[];
    const ambiguous:number[]=[];
    for(const [index,page] of model.getPages().entries()){
        signal?.throwIfAborted();
        const marks=readPdfPageDecorations(model,page).filter(item=>item.decoration.role===role);
        const seen=new Set<string>(),duplicates=new Set<string>();
        for(const {decoration:{id}} of marks){
            if(seen.has(id))duplicates.add(id);
            seen.add(id);
        }
        if(duplicates.size)ambiguous.push(index+1);
        for(const mark of marks){
            const {decoration:{id,face,grid},nodeId,text}=mark;
            if(duplicates.has(id))continue;
            const unit=page.userUnit||1;
            const style=role==='watermark'?{
                rotationDegrees:((mark.rotationDegrees!-(page.rotation||0)+540)%360)-180,
                fontSize:mark.fontSize!*unit,color:mark.color,opacity:mark.opacity??1,face,
                ...(grid?{spacing:[grid[2]*unit,grid[3]*unit]}:{}),
            }:undefined;
            targets.push({pageNumber:index+1,groupId:id,nodeId,text,...(style?{style}:{})});
        }
    }
    return {targets,ambiguous};
}

// Derive each target from the selected document's AST, including rotation,
// crop-box origin and UserUnit. Never accept arbitrary operations from a queue.
export function pdfWatermarkCopyPlan(model:RecordValue,requested:unknown,spec:RecordValue,
    environment:Parameters<typeof pdfSystemGlyphs>[1],signal?:AbortSignal){
    const pages=model.getPages();
    if(!Array.isArray(requested)||!requested.length||requested.length>200||new Set(requested).size!==requested.length||
        requested.some(n=>!Number.isSafeInteger(n)||n<1||n>pages.length))
        throw new Error('水印页码范围无效。');
    const {action,groupId,text}=spec;
    if(action!=='add'&&action!=='remove')throw new Error('请选择添加或删除水印。');
    const decoration={role:'watermark',id:groupId} as const;
    validatePdfDecoration({decoration,text,x:0,y:0});
    let advance=0;
    if(action==='add'){
        if(/[^\x20-\xff]/u.test(text)){
            const glyphs=pdfSystemGlyphs([text],environment);
            for(const char of text)advance+=glyphs[char]!.width/1000;
        }else{
            const widths=pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding);
            for(const char of text)advance+=(widths[char.charCodeAt(0)-32]??600)/1000;
        }
        if(!Number.isFinite(advance)||advance<=0)throw new Error('水印文字宽度无效。');
    }
    const edits:RecordValue[]=[],written:number[]=[],skipped:number[]=[];
    for(const pageNumber of requested){
        signal?.throwIfAborted();
        const page=pages[pageNumber-1];
        const same=readPdfPageDecorations(model,page).filter(d=>d.decoration.role==='watermark'&&d.decoration.id===groupId);
        if(action==='remove'){
            if(same.length!==1||same[0]!.text!==text){skipped.push(pageNumber);continue}
            edits.push({operation:'removePageWatermark',pageNumber,groupId,nodeId:same[0]!.nodeId});
        }else{
            if(same.length)throw new Error('第 '+pageNumber+' 页已有同组水印，请另选组名。');
            const {width,height}=pdfPageViewportSize(page);
            const angle=32,radians=angle*Math.PI/180,cos=Math.cos(radians),sin=Math.sin(radians);
            const size=Math.min(42,(width-32)/(advance*cos+sin),(height-32)/(advance*sin+cos));
            if(size<6)throw new Error('第 '+pageNumber+' 页无法容纳选定水印。');
            const [x,y]=transform(pdfPageToUserTransform(page),(width-advance*size*cos)/2,(height+advance*size*sin)/2);
            edits.push({operation:'appendText',pageNumber,x,y,text,decoration,fontSize:size/(page.userUnit||1),
                rotationDegrees:((page.rotation||0)+angle)%360,color:[176/255,35/255,42/255],opacity:.32});
        }
        written.push(pageNumber);
    }
    return {written,skipped,edits};
}

export function selectedPdfDecoration(model:RecordValue,page:RecordValue,selection:DecorationSelection) {
    const role=selection.kind==='pdf.removePageWatermark'?'watermark':decorationRole(selection.role);
    const matches=readPdfPageDecorations(model,page).filter(item=>item.decoration.role===role
        &&item.decoration.id===selection.groupId);
    const target=matches[0];
    if(matches.length!==1||!target||typeof selection.nodeId!=='string'||target.nodeId!==selection.nodeId)
        throw new Error(role==='watermark'?'未找到唯一可分离的水印，请重新选择。正文、页眉和不可区分的文字不会删除。'
            :'未找到唯一可分离的页面装饰，请重新选择。正文和其他组不会删除。');
    return target;
}

export function removePdfDecoration(model:RecordValue,page:RecordValue,entries:RecordValue,selection:DecorationSelection) {
    const {ref}=selectedPdfDecoration(model,page,selection);
    const kept=contents(model,entries.Contents).filter(item=>item?.kind!=='ref'
        ||item.objectNumber!==ref[0]||item.generationNumber!==ref[1]);
    if(kept.length)entries.Contents=kept;
    else delete entries.Contents;
}

export function replacePdfDecorations(model:RecordValue,page:RecordValue,entries:RecordValue,commands:AppendedText[]) {
    const groups=new Set<string>();
    for(const c of commands){
        if(!c.decoration)continue;
        const key=series(c.decoration);
        if(groups.has(key))throw new Error('同一页的装饰组不能重复写入');
        groups.add(key);
    }
    if(!groups.size)return;
    const matches=new Set<string>();
    const kept=contents(model,entries.Contents).filter(ref=>{
        const existing=authored(model,ref,page);
        if(!existing)return true;
        const key=series(existing.placement.decoration);
        if(!groups.has(key))return true;
        if(matches.has(key))throw new Error('装饰组无法唯一定位，请重新选择。');
        matches.add(key);
        return false;
    });
    if(kept.length)entries.Contents=kept;
    else delete entries.Contents;
}

// Only whole-document folios opt into renumbering. Bates stamps and partial
// runs remain attached to the original sheets, independent of PageLabels.
export function reflowPdfFolios(model:RecordValue,original:PdfPageModel[],pages:PdfPageModel[],
    pending:Map<string,AppendedText[]>,pageKey:(page:PdfPageModel)=>string) {
    const plans=new Map<string,{sample:Placement;count:number;page:PdfPageModel}>();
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
