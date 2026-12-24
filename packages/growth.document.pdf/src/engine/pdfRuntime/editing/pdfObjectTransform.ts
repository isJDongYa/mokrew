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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import { readPdfSemanticAst } from '../document/pdfSemanticAst.js';
import { readPdfAstOperation } from '../document/pdfDocumentAst.js';
import { decomposePdfImagePlacement } from '../content/pdfImagePlacement.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { localObjectMatrix,objectMatrix } from '../geometry/pdfObjectMatrix.js';
import { pdfPageToUserTransform } from '../geometry/pdfPageGeometry.js';
import { editableTextBlocks } from './pdfTextBlockGeometry.js';

type Ast=Parameters<typeof readPdfSemanticAst>[0];
type Target={documentId:string;revision:number;nodeId:string;streamIndex?:number;
    streamObjectNumber:number;streamGenerationNumber:number;transformOperatorIndex?:number};
type Selection = Pick<Target,'documentId'|'revision'|'nodeId'|'streamIndex'>;
type Member={type:'text'|'image'|'path'|'form';target:Selection};
type ObjectPick={type:Member['type'];target:Target;bounds:number[];imageName?:string};
type Request={pageNumber:number;members:Member[];pageTransform?:number[];arrangement?:string;aroundCenter?:boolean};

function memberType(type:unknown): type is Member['type'] {
    return type==='text'||type==='image'||type==='path'||type==='form';
}
function selected(value:unknown): value is Selection {
    return typeof value==='object' && value!==null && 'documentId' in value && typeof value.documentId==='string'
        && 'revision' in value && typeof value.revision==='number' && 'nodeId' in value && typeof value.nodeId==='string'
        && (!('streamIndex' in value) || value.streamIndex===undefined || typeof value.streamIndex==='number');
}
function isMember(value:unknown):value is Member {
    return typeof value==='object' && value!==null && 'type' in value && memberType(value.type)
        && 'target' in value && selected(value.target);
}
function placement(value:unknown): value is Target {
    return selected(value) && 'streamObjectNumber' in value && typeof value.streamObjectNumber==='number'
        && 'streamGenerationNumber' in value && typeof value.streamGenerationNumber==='number'
        && (!('transformOperatorIndex' in value) || value.transformOperatorIndex===undefined || typeof value.transformOperatorIndex==='number');
}
function numbers(value: unknown): value is number[] {
    return isList(value) && value.every(v => typeof v === 'number' && Number.isFinite(v));
}

export function readObjectTransform(request:Record<string,unknown>):Request {
    const {pageNumber,members,arrangement,pageTransform,aroundCenter}=request;
    if(typeof pageNumber!=='number' || !isList(members) || !members.length || members.length>256)
        throw new Error('请在同一页选取 1 至 256 个对象。');
    if(!members.every(isMember))throw new Error('对象选择与当前 AST 版本不一致。');
    if(arrangement!==undefined && typeof arrangement!=='string')throw new TypeError('排列操作无效。');
    if (aroundCenter!==undefined && typeof aroundCenter!=='boolean')throw new TypeError('对象中心选项无效。');
    if (pageTransform!==undefined && !numbers(pageTransform))throw new RangeError('PDF 对象变换矩阵无效或不可逆。');
    return omitUndefined({pageNumber,members,arrangement,pageTransform,aroundCenter});
}

function userBounds(box:number[],matrix:number[]) {
    const [a,b,c,d,e,f]=objectMatrix(matrix);
    const xs:number[]=[],ys:number[]=[];
    for (const x of [itemAt(box, 0),itemAt(box, 2)]) for(const y of [itemAt(box, 1),itemAt(box, 3)]){
        xs.push(a*x+c*y+e);
        ys.push(b*x+d*y+f);
    }
    return [Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
}

// Resolve every member in the same immutable revision. In particular the
// caller cannot replace the geometry of a selection with cached screen bounds.
function selection(ast:Ast,{members,pageNumber}:Request,environmentBonds: PdfEnvironment | undefined) {
    const page=ast.pages[pageNumber-1];
    if(!Number.isSafeInteger(pageNumber)||!page||!isList(members)||!members.length||members.length>256)
        throw new Error('请在同一页选取 1 至 256 个对象。');
    const key=(type:string,t:Selection)=>[type,t.nodeId,t.streamIndex??''].join('/');
    const wanted=new Set<string>();
    for(const member of members){
        const t=member?.target;
        if(!t?.nodeId || t.documentId!==ast.documentId || t.revision!==ast.revision)
            throw new Error('对象选择与当前 AST 版本不一致。');
        const id=key(member.type,t);
        if (wanted.has(id)) throw new Error('不能重复变换同一个对象。');
        wanted.add(id);
    }
    const picks:ObjectPick[]=[];
    if(members.some(m=>m.type==='text')){
        const revision={documentId:ast.documentId,revision:ast.revision};
        for(const {target,bounds} of editableTextBlocks(ast.model,page,revision,environmentBonds)){
            if(wanted.delete(key('text',target)))picks.push({type:'text',target,bounds});
        }
    }
    const toUser=pdfPageToUserTransform(page);
    let offset:number|undefined=0;
    for(let batch=0;wanted.size && offset!==undefined && batch<40;batch++){
        const query=readPdfSemanticAst(ast,{scope:'objects',page:pageNumber,limit:100,offset},{...optionalField('environmentBonds', environmentBonds)});
        if (!('items' in query) || query.unreadable.length) throw new Error('读取对象几何失败。');
        for (const row of query.items) {
            if (!row || typeof row !== 'object' || !('type' in row) || !memberType(row.type)
                || !('item' in row) || !row.item || typeof row.item !== 'object'
                || !('rect' in row) || !numbers(row.rect) || row.rect.length < 4
                || ('readOnly' in row && row.readOnly)) continue;
            const {type,item,rect}=row;
            const target = type==='image' ? ('editTarget' in item && item.editTarget) : ('source' in item && item.source);
            if (!placement(target) || !wanted.delete(key(type,target))) continue;
            const imageName = type==='image' && 'name' in item && typeof item.name==='string' ? item.name : undefined;
            picks.push({type,target,bounds:userBounds(rect,toUser),...(imageName !== undefined && { imageName })});
        }
        offset=query.nextOffset;
    }
    if (wanted.size || picks.some(p=>!p.bounds.every(Number.isFinite)))throw new Error('所选对象不存在、不可编辑或无法确定几何。');
    return picks;
}

function arrange(picks:ObjectPick[],mode:string) {
    const horizontal=['left','right','centerX','horizontal'].includes(mode);
    const spacing=mode==='horizontal'||mode==='vertical';
    if ((!horizontal&&!['bottom','top','centerY','vertical'].includes(mode)) || picks.length<(spacing?3:2))
        throw new Error('对齐至少需要两个对象，等距分布至少需要三个对象。');
    const i=horizontal?0:1;
    const ordered=picks.map(pick=>({pick,start:itemAt(pick.bounds, i),end:itemAt(pick.bounds, i+2)})).sort((a,b)=>a.start-b.start);
    const min=itemAt(ordered, 0).start,max=Math.max(...ordered.map(p=>p.end));
    const gap=(itemAt(ordered,ordered.length-1).end-min-ordered.reduce((sum,p)=>sum+p.end-p.start,0))/(ordered.length-1);
    let cursor=min;
    return ordered.flatMap(({pick,start,end})=>{
        const shift=spacing?cursor-start:['left','bottom'].includes(mode)?min-start:
            ['right','top'].includes(mode)?max-end:(min+max-start-end)/2;
        cursor+=end-start+gap;
        return Math.abs(shift)<1e-7 ? [] : [{pick,matrix:[1,0,0,1,horizontal?shift:0,horizontal?0:shift]}];
    });
}

export function planPdfObjectTransforms(ast:Ast,request:Request,environmentBonds: PdfEnvironment | undefined) {
    const {pageNumber,arrangement,pageTransform}=request;
    if ((arrangement===undefined)===(pageTransform===undefined))
        throw new Error('每次请选择一个矩阵变换或排列操作。');
    const members=selection(ast,request,environmentBonds);
    let transform=pageTransform;
    if(request.aroundCenter){
        const [a,b,c,d,e,f]=objectMatrix(pageTransform);
        const center=(i:number)=>(Math.min(...members.map(p=>itemAt(p.bounds, i)))+Math.max(...members.map(p=>itemAt(p.bounds, i+2))))/2;
        const x=center(0),y=center(1);
        transform=[a,b,c,d,e+x-a*x-c*y,f+y-b*x-d*y];
    }
    const planned=arrangement===undefined?members.map(pick=>({pick,matrix:objectMatrix(transform)})):arrange(members,arrangement);
    return planned.map(({pick:{type,target,imageName},matrix})=>{
        if (type==='image') {
            const index=target.transformOperatorIndex;
            const transform=index!==undefined && readPdfAstOperation(ast,target.nodeId)?.contentAst.nodes[index];
            if (index===undefined || !transform || transform.operator!=='cm') throw new Error('图片实例没有独立的放置矩阵。');
            const delta=localObjectMatrix(ast.model,itemAt(ast.pages, pageNumber-1),target,index,matrix);
            if (!numbers(transform.operands)) throw new Error('图片实例没有独立的放置矩阵。');
            const placement=decomposePdfImagePlacement(multiplyPdfMatrix(delta,transform.operands));
            if(!placement) throw new Error('图片变换后的几何无效。');
            return {kind:'pdf.setImagePlacement',pageNumber,target,imageName,flipX:false,rotation:0,skewX:0,...placement};
        }
        const kind=type==='form'?'pdf.transformFormInstance':type==='path'?'pdf.transformVectorShape':'pdf.setTextBlockGeometry';
        return {kind,target,pageNumber,pageTransform:matrix};
    });
}
