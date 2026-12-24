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
import { isList } from '@mokrew/contracts/field-values';
import { invertPdfMatrix, multiplyPdfMatrix } from './pdfGeometry.js';
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentAst.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

type Model=ReturnType<typeof parsePdfDocumentModel>;
type Page=ReturnType<Model['getPages']>[number];
export type PlacementTarget={streamObjectNumber:number;streamGenerationNumber:number;streamIndex?:number};

export function objectMatrix(value:unknown):import('../pdfTypes.js').PdfMatrix {
    if (isList(value) && value.length===6) {
        const [a,b,c,d,e,f]:readonly unknown[]=value;
        const valid=(n:unknown):n is number=>typeof n==='number' && Number.isFinite(n) && Math.abs(n)<=1e9;
        if(valid(a) && valid(b) && valid(c) && valid(d) && valid(e) && valid(f) && Math.abs(a*d-b*c)>=1e-10)
            return [a,b,c,d,e,f];
    }
    throw new RangeError('PDF 对象变换矩阵无效或不可逆。');
}

type Content=ReturnType<typeof readPdfDocumentContentStreamAst>;

function through(ast:Content,end:number,matrix:number[],stack:number[][]) {
    if(ast.opaque || end<0 || end>ast.nodes.length)throw new Error('无法验证对象的上级变换。');
    for(let i=0;i<end;i++) {
        const node=ast.nodes[i];
        if(!node)throw new Error('无法验证对象的上级变换。');
        if(node.operator==='q')stack.push(matrix);
        if(node.operator==='Q'){
            const saved=stack.pop();
            if(!saved)throw new Error('页面图形状态失衡。');
            matrix=saved;
        }
        if(node.operator==='cm')matrix=multiplyPdfMatrix(matrix,objectMatrix(node.operands));
    }
    return matrix;
}

function localDelta(matrix:number[],delta:unknown) {
    const inverse=invertPdfMatrix(objectMatrix(matrix));
    if(!inverse) throw new RangeError('PDF 对象变换矩阵无效或不可逆。');
    return objectMatrix(multiplyPdfMatrix(inverse,multiplyPdfMatrix(objectMatrix(delta),matrix)));
}

// A Form starts a new graphics state. Its Matrix and any cm before the
// selected Do are both part of the parent transform of this occurrence.
export function localFormMatrix(ast:Content,matrix:unknown,index:number,delta:unknown) {
    return localDelta(through(ast,index,objectMatrix(matrix),[]),delta);
}

// Contents arrays concatenate programs. A cm or a saved graphics state can
// originate in an earlier stream, including on a page with a nonzero crop.
export function localObjectMatrix(model:Model,page:Page,target:PlacementTarget,index:number,delta:unknown) {
    const raw=page.dict.entries.Contents;
    const sequence=model.resolve(raw);
    const streams=Array.isArray(sequence)?sequence:[raw];
    const stack:number[][]=[];
    let matrix:number[]=[1,0,0,1,0,0];
    for (const [at,ref] of streams.entries()) {
        const stream=model.resolve(ref);
        if (!isPdfStream(stream)) throw new Error('无法验证对象所在内容流。');
        const ast=readPdfDocumentContentStreamAst(model,stream,isPdfRef(ref) ? {ref} : {});
        const match=isPdfRef(ref) && ref.objectNumber===target.streamObjectNumber && ref.generationNumber===target.streamGenerationNumber &&
            (target.streamIndex===undefined || target.streamIndex===at);
        if(match && Number.isSafeInteger(index) && index>=0 && index<ast.nodes.length)
            return localDelta(through(ast,index,matrix,stack),delta);
        matrix=through(ast,ast.nodes.length,matrix,stack);
    }
    throw new Error('对象所在图形状态已改变。');
}
