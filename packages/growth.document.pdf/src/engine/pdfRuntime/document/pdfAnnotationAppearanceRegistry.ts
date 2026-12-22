import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue,pdfNumberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict,isPdfRef,isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfAnnotationAppearanceValue,pdfAnnotationIsVisible,pdfAnnotationSupportsGeneratedAppearance } from './pdfAnnotationAppearanceResolver.js';
import { PDF_STANDARD_ANNOTATION_SUBTYPES,isStandardPdfAnnotationSubtype } from './pdfAnnotationTypes.js';
import { pdfStructureRefKey,pdfStructureResolvedArray,pdfStructureResolvedDict,pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { pdfAnnotationAppearancePlacement, pdfFixedPrintWatermark } from '../geometry/pdfAnnotationGeometry.js';
import { pdfAnnotationEmbeddedPoster } from './pdfSpecialAnnotationStructure.js';
import { createPdfOptionalContentVisibilityContext } from '../content/pdfOptionalContentVisibility.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

const phases=['N','R','D'] as const;
type Dictionary={entries:Record<string,unknown>};
type Selected={source:'authored'|'normal-fallback';reference?:string;state?:string};

export function inspectPdfAnnotationAppearances(model:PdfDocumentModel,signal?:AbortSignal) {
  const entries=[];
  const screenLayers=createPdfOptionalContentVisibilityContext(model as typeof model & Parameters<typeof createPdfOptionalContentVisibilityContext>[0],{usage:'View'});
  const printLayers=createPdfOptionalContentVisibilityContext(model as typeof model & Parameters<typeof createPdfOptionalContentVisibilityContext>[0],{usage:'Print'});
  for (const page of model.getPages()) {
    signal?.throwIfAborted();
    let index=0;
    const annotations:unknown[]=pdfStructureResolvedArray(model,page.dict.entries.Annots);
    for (const value of annotations) {
      signal?.throwIfAborted();
      const annotation:Dictionary|null=pdfStructureResolvedDict(model,value);
      const subtype=pdfNameValue(model.resolve(annotation?.entries.Subtype));
      if (!annotation || !subtype) continue;
      const ref=isPdfRef(value) ? pdfStructureRefKey(value) ?? undefined : undefined;
      index++;
      const id='annot:'+(ref ?? index);
      const {entries:source}=annotation;
      const appearance:Dictionary|null=pdfStructureResolvedDict(model,source.AP);
      const state=subtype==='Popup' ? undefined : pdfNameValue(model.resolve(source.AS)) ?? undefined;
      const name=pdfStructureStringValue(model.resolve(source.NM));
      const rect=pdfNumberArray(model.resolve(source.Rect));
      const visibleRect=rect && (pdfFixedPrintWatermark(rect,annotation,page,value=>model.resolve(value))?.pageRect ?? rect);
      const selected=(phase:typeof phases[number]):Selected|undefined=>{
        const raw=pdfAnnotationAppearanceValue(model.objects,annotation,phase);
        const stream=model.resolve(raw);
        if (!isPdfStream(stream)) return undefined;
        const box=pdfNumberArray(model.resolve(stream.dict.entries.BBox));
        if (!rect || !box || !pdfAnnotationAppearancePlacement(rect,box,pdfNumberArray(model.resolve(stream.dict.entries.Matrix)) ?? undefined,
          annotation,page,value=>model.resolve(value))) return undefined;
        const variant=appearance?.entries[phase]!==undefined;
        const direct=model.resolve(variant ? appearance?.entries[phase] : appearance?.entries.N);
        const matched=isPdfDict(direct) ? Object.entries(direct.entries).find(([,value])=>model.resolve(value)===stream)?.[0] : undefined;
        return {source:phase==='N' || variant ? 'authored' : 'normal-fallback',
          reference:isPdfRef(raw) ? pdfStructureRefKey(raw) ?? undefined : undefined,
          ...(matched ? {state:state ?? matched} : {}),
        };
      };
      const appearances=Object.fromEntries(phases.flatMap(phase=>{
        const variant=selected(phase);
        return variant ? [[phase,variant]] : [];
      })) as Partial<Record<typeof phases[number],Selected>>;
      const normal=model.resolve(pdfAnnotationAppearanceValue(model.objects,annotation,'N'));
      const appearanceLayer=isPdfStream(normal) ? normal.dict.entries.OC : undefined;
      const view=pdfAnnotationIsVisible(annotation as Parameters<typeof pdfAnnotationIsVisible>[0],'View',model.objects) && [source.OC,appearanceLayer]
        .every(layer=>screenLayers.isOptionalContentVisible(layer as PdfValue,page.resources));
      const print=pdfAnnotationIsVisible(annotation as Parameters<typeof pdfAnnotationIsVisible>[0],'Print',model.objects) && [source.OC,appearanceLayer]
        .every(layer=>printLayers.isOptionalContentVisible(layer as PdfValue,page.resources));
      const use=appearances.N ? 'authored' : isPdfStream(pdfAnnotationEmbeddedPoster(model,value,subtype)) ? 'embedded-poster'
        : pdfAnnotationSupportsGeneratedAppearance(model,annotation as Parameters<typeof pdfAnnotationSupportsGeneratedAppearance>[1]) ? 'generated' : subtype==='Popup' && source.Parent ? 'interactive-popup' : 'none';
      entries.push({id,subtype,standard:isStandardPdfAnnotationSubtype(subtype),page:page.pageNumber,ref,name,view,print,use,appearances,
        ...(state ? {state} : {}),...(visibleRect ? {rect:visibleRect} : {})});
    }
  }
  return {standard:[...PDF_STANDARD_ANNOTATION_SUBTYPES],entries};
}
