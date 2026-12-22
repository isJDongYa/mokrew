import { IDENTITY_PDF_MATRIX, invertPdfMatrix, multiplyPdfMatrix } from './pdfGeometry.js';
import { pdfPageUserSpaceTransform, pdfPageViewportSize } from './pdfPageGeometry.js';
import { pdfDictFromValue, pdfNameValue, pdfNumberArray, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';

export function enclosingPdfRectangle(matrix: number[], box: number[]): [number, number, number, number] {
  const [a=1,b=0,c=0,d=1,e=0,f=0]=matrix;
  const points=[box[0]!,box[2]!].flatMap(x=>[box[1]!,box[3]!].map(y=>[a*x+c*y+e,b*x+d*y+f]));
  const x=points.map(point=>point[0]!);
  const y=points.map(point=>point[1]!);
  return [Math.min(...x),Math.min(...y),Math.max(...x),Math.max(...y)];
}

export function pdfFixedPrintWatermark(rect:number[], annotation: {entries:Record<string,unknown>}, page:unknown,
    resolve:(value:unknown)=>unknown) {
  if (pdfNameValue(resolve(annotation.entries.Subtype))!=='Watermark' || !page || typeof page!=='object'
      || !('mediaBox' in page) || !('rotation' in page)) return;
  const media=pdfNumberArray(page.mediaBox);
  const fixed=pdfDictFromValue(resolve(annotation.entries.FixedPrint));
  if (!fixed || pdfNameValue(resolve(fixed.entries.Type))!=='FixedPrint' || media?.length!==4 || rect.length!==4) return;
  const authored=pdfNumberArray(resolve(fixed.entries.Matrix));
  const matrix=authored?.length===6 ? authored : IDENTITY_PDF_MATRIX;
  const horizontal=pdfNumericValue(resolve(fixed.entries.H)) ?? 0;
  const vertical=pdfNumericValue(resolve(fixed.entries.V)) ?? 0;
  const mediaPage={cropBox:media,rotation:page.rotation,userUnit:1};
  const toMedia=pdfPageUserSpaceTransform(mediaPage as Parameters<typeof pdfPageUserSpaceTransform>[0]) as [number,number,number,number,number,number];
  const toPage=invertPdfMatrix(toMedia);
  if (!toPage) return;
  const {width,height}=pdfPageViewportSize(mediaPage as Parameters<typeof pdfPageViewportSize>[0]);
  const local=[0,0,Math.abs(rect[2]!-rect[0]!),Math.abs(rect[3]!-rect[1]!)];
  const placed=enclosingPdfRectangle(multiplyPdfMatrix([1,0,0,1,horizontal*width,vertical*height],matrix),local);
  if (!placed.every(Number.isFinite)) return;
  return { fixed,matrix,toMedia,toPage,target:placed,pageRect:enclosingPdfRectangle(toPage,placed) };
}

export function pdfAnnotationAppearancePlacement(rect:number[], bbox:number[], matrix:number[]|undefined,
    annotation:{entries:Record<string,unknown>}, page:unknown, resolve:(value:unknown)=>unknown) {
  const fixed=pdfFixedPrintWatermark(rect,annotation,page,resolve);
  const placement=pdfAppearancePlacement(fixed?.target ?? rect,bbox,matrix);
  return placement && (fixed ? multiplyPdfMatrix(fixed.toPage,placement.transform) : placement.transform);
}

export function pdfAppearancePlacement(rect: number[], bbox: number[], matrix?: number[]) {
  if (rect.length !== 4 || bbox.length !== 4 || ![...rect, ...bbox].every(Number.isFinite)) return;
  const appearanceMatrix = matrix?.length === 6 && matrix.every(Number.isFinite) ? matrix : IDENTITY_PDF_MATRIX;
  const [left, bottom, right, top] = enclosingPdfRectangle(appearanceMatrix, bbox);
  const width = Math.abs(rect[2]! - rect[0]!);
  const height = Math.abs(rect[3]! - rect[1]!);
  if (right === left || top === bottom || width === 0 || height === 0) return;
  const xScale = width / (right - left);
  const yScale = height / (top - bottom);
  const fit = [xScale, 0, 0, yScale, Math.min(rect[0]!, rect[2]!) - left * xScale, Math.min(rect[1]!, rect[3]!) - bottom * yScale];
  const transform = multiplyPdfMatrix(fit, appearanceMatrix);
  if (transform.every(Number.isFinite)) return { fit, transform };
}
