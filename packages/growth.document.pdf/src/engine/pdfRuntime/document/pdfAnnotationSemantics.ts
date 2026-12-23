import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type Entries = Record<string, any>;
const styledBorders=new Set(['Circle','Ink','Line','Polygon','PolyLine','Square','Widget','Link','FreeText']);

// Keep both declarations in the AST. The projection and the paint/flatten
// paths must agree even for /BS << >> with its implicit width.
type PaintSource = Pick<PdfDocumentModel,'objects'> & {version:string};
export function usePdfBorderStyle(model: PdfDocumentModel|PaintSource,entries:Entries) {
    const type=(resolvePdfValue(model.objects,entries.Subtype) as {value?: string} | undefined)?.value;
    if (!styledBorders.has(type!) || !isPdfDict(resolvePdfValue(model.objects,entries.BS))) return false;
    if (type==='FreeText' || type==='Link') {
        const version='version' in model ? model.version : effectivePdfVersion(model);
        return Number(version)>=(type==='FreeText'?1.7:1.2);
    }
    return true;
}

export function pdfMarkupData(model:PdfDocumentModel,raw:unknown) {
    const dict=model.resolve(raw);
    if (dict==null) return;
    const entries=isPdfDict(dict)?dict.entries:undefined;
    const subtype=(model.resolve(entries?.Subtype) as { value?: string })?.value;
    const type=(model.resolve(entries?.Type) as { value?: string })?.value;
    const version=Number(effectivePdfVersion(model));
    const reject=(reason:string)=>({subtype,valid:false,reason});
    if (type!=='ExData') return reject('type');
    if (version<1.7) return reject('version');
    if (subtype==='Markup3D') {
        const target=model.resolve(entries!['3DA']);
        if (!(typeof target==='string' || isPdfDict(target) && (model.resolve(target.entries.Subtype) as { value?: string })?.value==='3D'))
            return reject('3DA');
        if (!isPdfDict(model.resolve(entries!['3DV']))) return reject('3DV');
    } else if (subtype==='MarkupGeo' || subtype==='3DM') {
        if (version<2 && !pdfExtensionDeclarations(model).some(x=>x.prefix==='ADBE' &&
            [3,5,8].includes(x.level as number) && x.versionMatches && x.revisionMatches!==false)) return reject('extension');
        if (subtype==='3DM' && (!isPdfRef(entries!.M3DREF) || !isPdfDict(model.resolve(entries!.M3DREF))))
            return reject('M3DREF');
    } else return reject('subtype');
    return {subtype,valid:true};
}

const review=new Set(['Accepted','Rejected','Cancelled','Completed','None']);
const marked=new Set(['Marked','Unmarked']);
export function pdfReviewState(state:string|undefined,model:string|undefined) {
    if (!model) return state===undefined?{}:{invalidState:true};
    const values=model==='Marked'?marked:model==='Review'?review:undefined;
    if (!values || state!=null && !values.has(state)) return {invalidState:true};
    return {state:state??(model==='Marked'?'Unmarked':'None')};
}
