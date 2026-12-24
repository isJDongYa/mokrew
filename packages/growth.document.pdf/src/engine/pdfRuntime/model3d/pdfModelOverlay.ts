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
import {applyPdfDocumentAstMutation, type createPdfDocumentAst} from '../document/pdfDocumentAst.js';
import { maxPdfObjectNumber, pdfDict as dict, pdfName as name, pdfRef as ref, pdfStream as stream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import {serializePdfNumber} from '@mokrew/document/pdf/document/pdfIncrementalUpdate';

export function pdfModelOverlayDocument(ast:ReturnType<typeof createPdfDocumentAst>,overlayRef:string,width:number,height:number,scale:number) {
    const model=ast.model;
    const [objectNumber,generationNumber]=overlayRef.split(':').map(Number);
    if (objectNumber===undefined || generationNumber===undefined) throw new Error('Invalid PDF model overlay reference');
    const overlay={...ref(objectNumber),generationNumber:generationNumber};
    const last=maxPdfObjectNumber(model);
    const root=ref(last+1),pages=ref(last+2),page=ref(last+3),drawing=ref(last+4);
    const original=model.catalog.entries;
    const transform=[scale,0,0,scale,width/2,height/2].map(serializePdfNumber).join(' ');
    return applyPdfDocumentAstMutation(ast,{trailerEntries:{Root:root},objects:[
        {ref:root,value:dict({Type:name('Catalog'),Pages:pages,...(original.OCProperties === undefined ? {} : {OCProperties:original.OCProperties}),
            ...(original.OutputIntents === undefined ? {} : {OutputIntents:original.OutputIntents})})},
        {ref:pages,value:dict({Type:name('Pages'),Kids:[page],Count:1})},
        {ref:page,value:dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,width,height],Contents:drawing,
            Resources:dict({XObject:dict({Overlay:overlay})})})},
        {ref:drawing,value:stream(Buffer.from(`q ${transform} cm /Overlay Do Q`),{})},
    ]});
}
