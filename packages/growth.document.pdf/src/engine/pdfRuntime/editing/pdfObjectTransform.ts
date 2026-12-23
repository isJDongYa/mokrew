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
type Member={type:'text'|'image'|'path'|'form';target:Target};
type Hit={type:Member['type'];readOnly?:boolean;rect:number[];item:{source?:Target;editTarget?:Target;name?:string}};
type Pick=Member & {bounds:number[];imageName?:string};
type Request={pageNumber:number;members:Member[];pageTransform?:number[];arrangement?:string;aroundCenter?:boolean};

function userBounds(box:number[],matrix:number[]) {
    const [a,b,c,d,e,f]=objectMatrix(matrix);
    const xs:number[]=[],ys:number[]=[];
    for (const x of [box[0]!,box[2]!]) for(const y of [box[1]!,box[3]!]){
        xs.push(a*x+c*y+e);
        ys.push(b*x+d*y+f);
    }
    return [Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)];
}

// Resolve every member in the same immutable revision. In particular the
// caller cannot replace the geometry of a selection with cached screen bounds.
function selection(ast:Ast,{members,pageNumber}:Request,environmentBonds: PdfEnvironment | undefined) {
    const page=ast.pages[pageNumber-1];
    if(!Number.isSafeInteger(pageNumber)||!page||!Array.isArray(members)||!members.length||members.length>256)
        throw new Error('请在同一页选取 1 至 256 个对象。');
    const key=(type:string,t:Target)=>[type,t.nodeId,t.streamIndex??''].join('/');
    const wanted=new Set<string>();
    for(const member of members){
        const t=member?.target;
        if(!t?.nodeId || t.documentId!==ast.documentId || t.revision!==ast.revision)
            throw new Error('对象选择与当前 AST 版本不一致。');
        const id=key(member.type,t);
        if (wanted.has(id)) throw new Error('不能重复变换同一个对象。');
        wanted.add(id);
    }
    const picks:Pick[]=[];
    if(members.some(m=>m.type==='text')){
        const revision={documentId:ast.documentId,revision:ast.revision};
        for(const {target,bounds} of editableTextBlocks(ast.model,page,revision,environmentBonds)){
            if(wanted.delete(key('text',target)))picks.push({type:'text',target,bounds});
        }
    }
    const toUser=pdfPageToUserTransform(page);
    let offset:number|undefined=0;
    for(let batch=0;wanted.size && offset!==undefined && batch<40;batch++){
        const query=readPdfSemanticAst(ast,{scope:'objects',page:pageNumber,limit:100,offset},{environmentBonds});
        if (!('items' in query) || query.unreadable.length) throw new Error('读取对象几何失败。');
        for(const row of query.items as unknown as Hit[]){
            const {type,item,rect}=row;
            const target=type==='image'?item.editTarget:item.source;
            if(!target || row.readOnly || !rect || !wanted.delete(key(type,target)))continue;
            picks.push({type,target,bounds:userBounds(rect,toUser),...(type==='image'?{imageName:item.name}:{})});
        }
        offset=query.nextOffset;
    }
    if (wanted.size || picks.some(p=>!p.bounds.every(Number.isFinite)))throw new Error('所选对象不存在、不可编辑或无法确定几何。');
    return picks;
}

function arrange(picks:Pick[],mode:string) {
    const horizontal=['left','right','centerX','horizontal'].includes(mode);
    const spacing=mode==='horizontal'||mode==='vertical';
    if ((!horizontal&&!['bottom','top','centerY','vertical'].includes(mode)) || picks.length<(spacing?3:2))
        throw new Error('对齐至少需要两个对象，等距分布至少需要三个对象。');
    const i=horizontal?0:1;
    const ordered=picks.map(pick=>({pick,start:pick.bounds[i]!,end:pick.bounds[i+2]!})).sort((a,b)=>a.start-b.start);
    const min=ordered[0]!.start,max=Math.max(...ordered.map(p=>p.end));
    const gap=(ordered.at(-1)!.end-min-ordered.reduce((sum,p)=>sum+p.end-p.start,0))/(ordered.length-1);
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
    if(request.aroundCenter!==undefined && typeof request.aroundCenter!=='boolean')throw new TypeError('对象中心选项无效。');
    if(request.aroundCenter){
        const [a,b,c,d,e,f]=objectMatrix(pageTransform);
        const center=(i:number)=>(Math.min(...members.map(p=>p.bounds[i]!))+Math.max(...members.map(p=>p.bounds[i+2]!)))/2;
        const x=center(0),y=center(1);
        transform=[a,b,c,d,e+x-a*x-c*y,f+y-b*x-d*y];
    }
    const planned=arrangement===undefined?members.map(pick=>({pick,matrix:objectMatrix(transform)})):arrange(members,arrangement);
    return planned.map(({pick:{type,target,imageName},matrix})=>{
        if (type==='image') {
            const index=target.transformOperatorIndex;
            const transform=index!==undefined && readPdfAstOperation(ast,target.nodeId)?.contentAst.nodes[index];
            if (index===undefined || !transform || transform.operator!=='cm') throw new Error('图片实例没有独立的放置矩阵。');
            const delta=localObjectMatrix(ast.model,ast.pages[pageNumber-1]!,target,index,matrix);
            const placement=decomposePdfImagePlacement(multiplyPdfMatrix(delta,transform.operands as number[]));
            if(!placement) throw new Error('图片变换后的几何无效。');
            return {kind:'pdf.setImagePlacement',pageNumber,target,imageName,flipX:false,rotation:0,skewX:0,...placement};
        }
        const kind=type==='form'?'pdf.transformFormInstance':type==='path'?'pdf.transformVectorShape':'pdf.setTextBlockGeometry';
        return {kind,target,pageNumber,pageTransform:matrix};
    });
}
