import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfOutputIntentSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { extractPdfOutputIntents } from './pdfOutputIntentStructure.js';
import { pdfStructureRefKey, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue } from './pdfDocumentStructureHelpers.js';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfCmykLabTable } from '../color/pdfCmykClut.js';
import { transformPdfIccColor } from '../color/pdfIccRuntime.js';

const deviceSpaces: Record<string, import('../pdfTypes.js').PdfDeviceColorSpaceName> = { GRAY:'DeviceGray', RGB:'DeviceRGB', CMYK:'DeviceCMYK' };
const deviceChannels = { GRAY:1, RGB:3, CMYK:4 };

export function selectPdfProofProfile(document: PdfDocumentModel, pageNumber: number, id: string, environmentBonds: PdfEnvironment) {
  const profile = extractPdfOutputIntents(document).find(item=>item.id===id && (!(item as PdfOutputIntentSnapshot & { pageNumber?: number }).pageNumber || (item as PdfOutputIntentSnapshot & { pageNumber?: number }).pageNumber===pageNumber));
  const destination = profile?.destinationOutputProfile;
  const color = destination?.colorSpace?.trim();
  const kind = deviceSpaces[color as keyof typeof deviceSpaces];
  const components = deviceChannels[color as keyof typeof deviceChannels];
  if (!profile || !kind || destination?.validHeader !== true || destination.colorComponents !== components) {
    throw new Error('The selected output intent has no supported embedded ICC profile for this page.');
  }
  const page=(profile as PdfOutputIntentSnapshot & { pageNumber?: number }).pageNumber && document.getPages()[(profile as PdfOutputIntentSnapshot & { pageNumber?: number }).pageNumber!-1];
  const scope=page ? page.dict : document.catalog;
  const prefix='output-intent:' + (page ? 'page:' + page.pageNumber + ':' : '');
  const matching=pdfStructureResolvedArray(document,scope.entries.OutputIntents).find((value,index)=>
    prefix+(isPdfRef(value) ? pdfStructureRefKey(value) : index+1) === id);
  const intent=pdfStructureResolvedDict(document,matching);
  const stream=pdfStructureResolvedValue(document,intent?.entries.DestOutputProfile);
  if (!isPdfStream(stream)) throw new Error('PDF output intent ICC stream is unavailable.');
  const bytes=decodePdfEmbeddedStreamData(document.objects,stream);
  const table=components===4 && pdfCmykLabTable(bytes);
  const convert=(values: number[],intentName: string) => table && intentName==='RelativeColorimetric' ? table(values)
    : transformPdfIccColor(environmentBonds,bytes,components,values,intentName) ?? (table ? table(values) : null);
  if (!convert(new Array<number>(components).fill(0),'RelativeColorimetric')) {
    throw new Error('The selected ICC profile cannot be used for this color simulation.');
  }
  return { profile, bytes, proofSpace:{ kind:'ICCBased' as const, components, range:Array.from({length:components},()=>[0,1]).flat(),
    alternate:{kind}, transform:convert } };
}
