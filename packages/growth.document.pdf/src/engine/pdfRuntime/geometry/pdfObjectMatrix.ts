import { invertPdfMatrix, multiplyPdfMatrix } from './pdfGeometry.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

type Model=ReturnType<typeof parsePdfDocumentModel>;
type Page=ReturnType<Model['getPages']>[number];
export type PlacementTarget={streamObjectNumber:number;streamGenerationNumber:number;streamIndex?:number};

export function objectMatrix(value:unknown) {
    if (!Array.isArray(value) || value.length!==6 || !Array.from(value).every(n=>Number.isFinite(n)&&Math.abs(n)<=1e9)
        || Math.abs(value[0]*value[3]-value[1]*value[2])<1e-10) throw new RangeError('PDF 对象变换矩阵无效或不可逆。');
    return value as [number,number,number,number,number,number];
}

// Contents arrays concatenate programs. A cm or a saved graphics state can
// originate in an earlier stream, including on a page with a nonzero crop.
export function localObjectMatrix(model:Model,page:Page,target:PlacementTarget,index:number,delta:unknown) {
    const transform=objectMatrix(delta);
    const raw=page.dict.entries.Contents;
    const sequence=model.resolve(raw);
    const streams=Array.isArray(sequence)?sequence:[raw];
    const stack:number[][]=[];
    let matrix:number[]=[1,0,0,1,0,0];
    for (const [at,ref] of streams.entries()) {
        const stream=model.resolve(ref);
        if (!isPdfStream(stream)) throw new Error('无法验证对象所在内容流。');
        const ast=readPdfDocumentContentStreamAst(model,stream,{ref});
        if (ast.opaque) throw new Error('无法验证对象的上级变换。');
        const match=isPdfRef(ref) && ref.objectNumber===target.streamObjectNumber && ref.generationNumber===target.streamGenerationNumber &&
            (target.streamIndex===undefined || target.streamIndex===at);
        for (const [i,node] of ast.nodes.entries()) {
            if (match && i===index) {
                const inverse=invertPdfMatrix(objectMatrix(matrix))!;
                return objectMatrix(multiplyPdfMatrix(inverse,multiplyPdfMatrix(transform,matrix)));
            }
            if (node.operator==='q') stack.push(matrix);
            if (node.operator==='Q') {
                if (!stack.length) throw new Error('页面图形状态失衡。');
                matrix=stack.pop()!;
            }
            if (node.operator==='cm') matrix=multiplyPdfMatrix(matrix,objectMatrix(node.operands));
        }
    }
    throw new Error('对象所在图形状态已改变。');
}
