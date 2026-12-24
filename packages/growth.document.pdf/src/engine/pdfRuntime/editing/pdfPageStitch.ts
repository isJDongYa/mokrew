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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { readPdfDocumentContentStreamAst, createPdfAuthoredContentStreamAst } from '../document/pdfDocumentContentAst.js';
import { extractPdfPageLabels } from '../document/pdfPageLabelStructure.js';
import { pdfPageUserSpaceTransform, pdfPageViewportSize } from '../geometry/pdfPageGeometry.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfPageLabelNumberTree } from '@mokrew/document/pdf/document/pdfPageLabelNumberTree';
import { editablePageTreeContext, materializePdfPageTreeLeafEntries, validatePdfPageSelection } from './pdfPageSequence.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';

type Ref=ReturnType<typeof pdfRef>;
type Entries=Record<string,PdfValue>;
type Operation=Parameters<typeof createPdfAuthoredContentStreamAst>[2][number];
type Page=ReturnType<PdfDocumentModel['getPages']>[number];
type Placement={matrix:number[];bounds:number[];page:Page};
type Command={pageNumbers:number[];direction:'horizontal'|'vertical'|'grid';columns?:number};
const key=(ref:Ref)=>objectKey(ref.objectNumber,ref.generationNumber);
const indirect=(v:unknown):v is Ref=>isPdfRef(v);
const dict=isPdfDict;

function point({matrix:m}:Placement,x:number,y:number):[number,number]{
    return [itemAt(m, 0)*x+itemAt(m, 2)*y+itemAt(m, 4),itemAt(m, 1)*x+itemAt(m, 3)*y+itemAt(m, 5)];
}
function rectangle(place:Placement,box:PdfValue|undefined):[number,number,number,number] {
    if(!Array.isArray(box)||box.length!==4||!box.every((n):n is number=>typeof n==='number' && Number.isFinite(n)))throw new Error('页面区域坐标无效。');
    const [x,y]=point(place,itemAt(box, 0),itemAt(box, 1));
    const [u,v]=point(place,itemAt(box, 2),itemAt(box, 3));
    return [Math.min(x,u),Math.min(y,v),Math.max(x,u),Math.max(y,v)];
}

export function planPdfPageStitch(model:PdfDocumentModel,{pageNumbers,direction,columns}:Command){
    const pages=model.getPages();
    validatePdfPageSelection(pageNumbers,pages.length);
    if (pageNumbers.length<2 || pageNumbers.length>16 || !['horizontal','vertical','grid'].includes(direction))
        throw new RangeError('请按拼接顺序选择 2 至 16 页并指定方向。');
    if(model.catalog.entries.DPartRoot!==undefined)throw new Error('带印刷分段的页面不能直接拼接。');
    const tree=editablePageTreeContext(model,pages);
    const selected=pageNumbers.map(i=>itemAt(pages, i-1));
    const anchor=itemAt(selected, 0),first=anchor.pageRef;
    const perRow=direction==='grid'?columns:direction==='horizontal'?selected.length:1;
    if(!perRow||!Number.isSafeInteger(perRow)||perRow<1||perRow>selected.length
        ||direction!=='grid'&&columns!==undefined)throw new RangeError('请检查拼接列数。');
    const sizes=selected.map(page=>pdfPageViewportSize(page));
    const widths=Array<number>(perRow).fill(0),heights=Array<number>(Math.ceil(selected.length/perRow)).fill(0);
    sizes.forEach(({width,height},i)=>{
        const col=i%perRow,row=Math.floor(i/perRow);
        widths[col]=Math.max(itemAt(widths, col),width);
        heights[row]=Math.max(itemAt(heights, row),height);
    });
    const sum=(values:number[])=>values.reduce((a,b)=>a+b,0);
    const width=sum(widths),height=sum(heights);
    if(!(width>0&&height>0&&width<=14400&&height<=14400))throw new Error('拼接范围超过纸张上限。');
    let number=maxPdfObjectNumber(model);
    const next=()=>pdfRef(++number);
    const placed=new Map<string,Placement>();
    const changes=new Map<string,{ref:Ref;value:PdfValue}>();
    const put=(ref:Ref,value:PdfValue)=>changes.set(key(ref),{ref,value});
    const contentStreams:{ref:Ref;ast:ReturnType<typeof createPdfAuthoredContentStreamAst>}[]=[];
    function program(nodes:Operation[],metadata:Entries={},source?:ReturnType<typeof readPdfDocumentContentStreamAst>){
        const ref=next();
        put(ref,pdfStream(Buffer.alloc(0),metadata));
        contentStreams.push({ref,ast:createPdfAuthoredContentStreamAst(model,ref,nodes,source)});
        return ref;
    }
    const resources:Entries={},drawing:Operation[]=[];
    const links:Ref[]=[];
    const known=new Set<string>();
    const list=(value:unknown):unknown[]=>{
        const items=model.resolve(value);
        return isList(items)?items:items==null?[]:[value];
    };
    for(const [i,page] of selected.entries()){
        const {width:w,height:h}=itemAt(sizes, i);
        const x=sum(widths.slice(0,i%perRow));
        const y=height-h-sum(heights.slice(0,Math.floor(i/perRow)));
        const matrix=[...pdfPageUserSpaceTransform(page)];
        matrix[4]=itemAt(matrix,4)+x;matrix[5]=itemAt(matrix,5)+y;
        const place={page,matrix,bounds:[x,y,x+w,y+h]};
        placed.set(key(page.pageRef),place);
        const e=page.dict.entries;
        if(['B','AA','StructParents','VP','DPart','PresSteps'].some(name=>e[name]!==undefined))
            throw new Error('拼接含结构标签、动作、文章链或测量视口的页面会破坏关联，已保留原页。');
        // Isolated Form resources allow identically named image/font resources on different pages.
        const nodes:Operation[]=[];
        let depth=0;
        const chunks=list(e.Contents);
        let single:ReturnType<typeof readPdfDocumentContentStreamAst>|undefined;
        for(const ref of chunks){
            const stream=model.resolve(ref);
            if(!indirect(ref)||!isPdfStream(stream)||stream.dict.entries.F!==undefined)throw new Error('无法拼接外部或缺失的内容流。');
            const ast=readPdfDocumentContentStreamAst(model,stream,{ref});
            if(ast.opaque||ast.trailingOperandCount)throw new Error('无法拼接含不完整内容流的页面。');
            if(chunks.length===1)single=ast;
            for(const node of ast.nodes){
                if(node.operator==='q')depth++;
                if(node.operator==='Q' && --depth<0)throw new Error('拼接前需修复图形状态。');
                if (single) nodes.push(node);
                else {
                    const {nodeId:_id,meta:_meta,...operation}=node;
                    nodes.push(operation);
                }
            }
        }
        if(depth)throw new Error('拼接前需闭合图形状态。');
        const name='Part'+(i+1);
        resources[name]=program(nodes,{Type:pdfName('XObject'),Subtype:pdfName('Form'),FormType:1,
            BBox:page.cropBox,Resources:page.resources,...(e.Group?{Group:e.Group}:{})},single);
        drawing.push({operator:'q',operands:[]},{operator:'cm',operands:matrix},
            {operator:'Do',operands:[pdfName(name)]},{operator:'Q',operands:[]});
        for(const ref of list(e.Annots)){
            const value=model.resolve(ref);
            if(!indirect(ref)||!dict(value)||known.has(key(ref))||pdfNameValue(value.entries.Subtype)!=='Link'||
                ['StructParent','AP','Popup','IRT'].some(k=>value.entries[k]!==undefined))
                throw new Error('拼接只能迁移独立链接，其他批注和表单请先另存扁平化副本。');
            known.add(key(ref));
            const r=rectangle(place,model.resolve(value.entries.Rect));
            const clipped=[Math.max(x,r[0]),Math.max(y,r[1]),Math.min(x+w,r[2]),Math.min(y+h,r[3])];
            if(itemAt(clipped, 0)>=itemAt(clipped, 2)||itemAt(clipped, 1)>=itemAt(clipped, 3)){
                // A cut page may contain an annotation belonging entirely to the other half.
                const {P:_parent,...detached}=value.entries;
                put(ref,pdfDict(detached));
                continue;
            }
            const values:Entries={...value.entries,P:first,Rect:clipped};
            if(values.QuadPoints!==undefined){
                const q=model.resolve(values.QuadPoints);
                if(!Array.isArray(q)||q.length%8||!q.every((n):n is number=>typeof n==='number' && Number.isFinite(n)))throw new Error('链接四边形无效。');
                const transformed:number[]=[];
                for(let i=0;i<q.length;i+=2){
                    const x=q[i],y=q[i+1];
                    if(x===undefined||y===undefined)throw new Error('链接四边形无效。');
                    transformed.push(...point(place,x,y));
                }
                values.QuadPoints=transformed;
            }
            put(ref,pdfDict(values));
            links.push(ref);
        }
    }
    // Retarget direct and indirect destinations before discarding any leaf.
    // An unrecognized reference to an omitted page must not silently drag it into the output.
    const removed=new Set(selected.slice(1).map(p=>key(p.pageRef)));
    function move(v:PdfValue,depth=0):PdfValue {
        if (depth>128)throw new Error('页面关联对象层次过深。');
        if(Array.isArray(v)){
            const place=indirect(v[0])?placed.get(key(v[0])):undefined;
            const kind=pdfNameValue(v[1]);
            if(place && ['XYZ','Fit','FitB','FitR','FitV','FitBV','FitH','FitBH'].includes(kind ?? '')){
                if(kind==='FitR') {
                    const rect=v.slice(2);
                    if (!rect.every((n):n is number=>typeof n==='number')) throw new Error('页面区域坐标无效。');
                    return [first,pdfName('FitR'),...rectangle(place,rect)];
                }
                if(kind==='XYZ' && typeof v[2]==='number' && typeof v[3]==='number' && Number.isFinite(v[2]) && Number.isFinite(v[3]))
                    return [first,pdfName('XYZ'),...point(place,v[2],v[3]),v[4]??null];
                return [first,pdfName('FitR'),...place.bounds];
            }
            const result=v.map(t=>move(t,depth+1));
            return result.some((t,i)=>t!==v[i])?result:v;
        }
        if (dict(v)){
            const entries={...v.entries};
            let changed=false;
            for(const [name,part] of Object.entries(entries)){
                const mapped=move(part,depth+1);
                if(mapped!==part){changed=true;entries[name]=mapped;}
            }
            if(changed)return pdfDict(entries);
        }
        if(indirect(v)&&removed.has(key(v)))throw new Error('其他对象仍指向待拼接页，无法识别目标位置。');
        return v;
    }
    const kept=pages.filter(p=>!removed.has(key(p.pageRef)));
    const labels=extractPdfPageLabels(model).pageLabels;
    const root=model.trailer.entries.Root;
    if(!indirect(root))throw new Error('页面目录无效。');
    if(labels.length){
        const ranges=kept.map((p,pageIndex)=>{
            const value=labels[pages.indexOf(p)];
            return {pageIndex,style:value?value.style:'D',start:value?.number??pageIndex+1,
                ...(value?.prefix?{prefix:encodeFormValue(value.prefix)}:{})};
        });
        put(root,pdfDict({...model.catalog.entries,PageLabels:pdfPageLabelNumberTree(ranges,{dict:pdfDict,name:pdfName})}));
    }
    const output={Type:pdfName('Page'),Parent:tree.rootRef,MediaBox:[0,0,width,height],
        CropBox:[0,0,width,height],Rotate:0,
        Resources:pdfDict({XObject:pdfDict(resources)}),Contents:program(drawing),...(links.length?{Annots:links}:{})};
    for(const p of pages) {
        if(p===anchor)put(first,pdfDict(output));
        else if(removed.has(key(p.pageRef))){
            const {Parent:_old,...detached}=p.dict.entries;
            put(p.pageRef,pdfDict(detached));
        }else put(p.pageRef,pdfDict(materializePdfPageTreeLeafEntries(model,p,tree.rootRef)));
    }
    const skip=new Set<string>();
    for(const node of tree.nodes.values()){
        const main=key(node.ref)===key(tree.rootRef);
        const kids=main?kept.map(p=>p.pageRef):[];
        const values:Entries={...node.value.entries,Kids:node.kidsRef??kids,Count:kids.length};
        if(!main)delete values.Parent;
        if(node.kidsRef){put(node.kidsRef,kids);skip.add(key(node.kidsRef));}
        put(node.ref,pdfDict(values));
        skip.add(key(node.ref));
    }
    const owners=new Set<string>();
    for(const id of placed.keys())for(const edge of model.objectReferences.incoming.get(id)??[]){
        if(!edge.fromKey)throw new Error('文档结尾仍引用待拼接页。');
        if(!skip.has(edge.fromKey))owners.add(edge.fromKey);
    }
    for(const owner of owners){
        const object=changes.get(owner)??model.objects.get(owner);
        if (!object)throw new Error('缺失页面关联对象。');
        if(isPdfStream(object.value))throw new Error('存在无法安全迁移的流引用。');
        const updated=move(object.value);
        if(updated!==object.value){
            const [n,g]=owner.split(' ').map(Number);
            if(n===undefined || g===undefined)throw new Error('无效的页面引用。');
            put({...pdfRef(n),generationNumber:g},updated);
        }
    }
    return {objects:[...changes.values()],contentStreams};
}
