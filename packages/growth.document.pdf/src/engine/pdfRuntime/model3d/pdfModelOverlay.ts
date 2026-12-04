import {applyPdfMutationToDocumentModel} from '../document/pdfDocumentModel.js';
import type {PdfDocumentModel} from '../document/pdfDocumentModel.js';
import {maxPdfObjectNumber,pdfDict as dict,pdfName as name,pdfRef as ref,pdfStream as stream} from '../editing/pdfSessionMutationValues.js';
import {serializePdfNumber} from '../document/pdfIncrementalUpdate.js';

export function pdfModelOverlayDocument(model:PdfDocumentModel,overlayRef:string,width:number,height:number,scale:number) {
    const [objectNumber,generationNumber]=overlayRef.split(':').map(Number);
    const overlay={...ref(objectNumber!),generationNumber:generationNumber!};
    const last=maxPdfObjectNumber(model);
    const root=ref(last+1),pages=ref(last+2),page=ref(last+3),drawing=ref(last+4);
    const original=model.catalog.entries;
    const transform=[scale,0,0,scale,width/2,height/2].map(serializePdfNumber).join(' ');
    return applyPdfMutationToDocumentModel(model,{trailerEntries:{Root:root},objects:[
        {ref:root,value:dict({Type:name('Catalog'),Pages:pages,OCProperties:original.OCProperties,
            OutputIntents:original.OutputIntents})},
        {ref:pages,value:dict({Type:name('Pages'),Kids:[page],Count:1})},
        {ref:page,value:dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,width,height],Contents:drawing,
            Resources:dict({XObject:dict({Overlay:overlay})})})},
        {ref:drawing,value:stream(Buffer.from(`q ${transform} cm /Overlay Do Q`),{})},
    ]});
}
