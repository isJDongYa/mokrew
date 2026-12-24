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
import { readPdfDocumentContentStreamAst } from '../document/pdfDocumentContentAst.js';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import type { pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { isPdfPageBackground } from './pdfPageSurfaceEditing.js';

// A page's streams form one program. A new q only saves the state left by the
// old program. Localize that program before adding text or placing images.
const leaks = new Set(['cm','W','W*','gs','Tc','Tw','Tz','Tr','Ts','ri','i']);

export function isolatePdfPageOverlayState(model:PdfDocumentModel, contents:import('@mokrew/document/pdf/syntax/pdfValues').PdfValue,
    makeStream:(operators:string[])=>ReturnType<typeof pdfRef>) {
    if(contents==null)return contents;
    const resolved=model.resolve(contents);
    const refs=Array.isArray(resolved)?[...resolved]:[contents];
    let depth=0, changed=false, first=0;
    for(const [index,ref] of refs.entries()){
        const stream=model.resolve(ref);
        if(!isPdfStream(stream))throw new Error('页面内容不完整，无法安全叠加文字或图片。');
        if(!index && isPdfPageBackground(stream)) first=1;
        const ast=readPdfDocumentContentStreamAst(model,stream,isPdfRef(ref)?{ref}:{});
        if(ast.opaque){changed=true;continue}
        for(const node of ast.nodes){
            if(node.operator==='q')depth++;
            else if(node.operator==='Q'){
                if(!depth)throw new Error('页面图形状态不平衡，无法安全叠加文字或图片。');
                depth--;
            }else if(!depth&&leaks.has(node.operator))changed=true;
        }
    }
    if(depth)throw new Error('页面图形状态未恢复，无法安全叠加文字或图片。');
    if(!changed)return contents;
    refs.splice(first,0,makeStream(['q']));
    refs.push(makeStream(['n','Q']));
    return refs;
}
