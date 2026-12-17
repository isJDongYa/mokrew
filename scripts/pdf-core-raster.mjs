import * as fs from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {engine} from './pdf-core-runtime.mjs';

const base=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const load=path=>import(pathToFileURL(join(base,'document/dist/canvas/'+path+'.js')));
const {renderPdfPageToCanvas:paint}=await load('pdfCanvasDevice');
const {replacePdfImageUrls:images}=await load('images');
const {createPdfPreviewDocumentSourceFromAst:reader}=await engine('pdfEngine');
const {createCanvas,Image,DOMMatrix}=createRequire(join(base,'growth.document.pdf/dist/format.js'))('@napi-rs/canvas');
export const environmentBonds={
  requireById:id=>id==='mokrew.trait.environment.module'?{createRequire}:
    id==='mokrew.trait.environment.process'?{environment:()=>({ECHO_PDF_SYSTEM_FONT_PATHS:process.env.MOKREW_PDF_TEST_FONT_MAP})}:
    id==='mokrew.trait.environment.filesystem'?fs:undefined,
};

export async function raster(name,ast,pageNumber,scale,bonds=environmentBonds) {
  const view=reader(name,ast,{environmentBonds:bonds});
  const snapshot=await view.createPreviewSnapshot((_,key)=>'echo-resource:'+key,{pageOffset:pageNumber-1,pageLimit:1});
  const page=await images(snapshot.pages[0],async id=>{
    const {buffer,mimeType}=await view.readImageResourceBuffer(id);
    return 'data:'+mimeType+';base64,'+buffer.toString('base64');
  });
  const canvas=createCanvas(1,1);
  await paint({page,canvas,renderResources:snapshot.renderResources,scale,
    browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
  return canvas.toBuffer('image/png');
}
