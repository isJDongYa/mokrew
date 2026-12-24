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
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfDict} from '@mokrew/document/pdf/syntax/pdfValues';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {PdfDocumentModel} from './pdfDocumentModel.js';

const kinds=new Map([
    ['Structural',new Set(['Cutting','PartialCutting','ReversePartialCutting','Creasing','ReverseCreasing',
        'CuttingCreasing','ReverseCuttingCreasing','PartialCuttingCreasing','ReversePartialCuttingCreasing',
        'Drilling','Gluing','FoilStamping','ColdFoilStamping','Embossing','Debossing','Perforating','Bleed',
        'VarnishFree','InkFree','InkVarnishFree','Folding','Punching','Stapling'])],
    ['Positions',new Set(['Hologram','Barcode','ContentArea','CodingMarking','Imprinting','StationInfo','PlateStamping','OverstepArea'])],
    ['PlateMaking',new Set(['Cutting','Bleed','NoMark'])],
]);
const groups=new Set([...kinds.keys(),'Dimensions','Braille','Legend','White','Varnish','Primer']);

// The processing step belongs to the OCG, independently of its view and
// print visibility. Other uses of GTS_Metadata need not define a step.
export function pdfProcessingStep(model:PdfDocumentModel,raw:unknown) {
    const target=model.resolve(raw);
    if(!isPdfDict(target) || pdfNameValue(model.resolve(target.entries.Type))!=='OCG')return;
    const value=model.resolve(target.entries.GTS_Metadata);
    if(value==null)return;
    const issues:{field:string;reason:string}[]=[];
    const fail=(field:string,reason:string)=>issues.push({field,reason});
    if(!isPdfDict(value)){
        fail('GTS_Metadata','type');
        return {issues};
    }
    const e=value.entries;
    if(!Object.keys(e).some(k=>k.startsWith('GTS_ProcSteps')))return;
    function get(key:string,required:boolean){
        const v=model.resolve(e[key]);
        const text=pdfNameValue(v);
        if(v==null){if(required)fail(key,'missing-required')}
        else if(!text)fail(key,'type');
        return text??undefined;
    }
    if(Number(effectivePdfVersion(model))<1.7)fail('GTS_Metadata','version');
    const group=get('GTS_ProcStepsGroup',true);
    if(group && !groups.has(group))fail('GTS_ProcStepsGroup','name');
    const allowed=group?kinds.get(group):undefined;
    const type=get('GTS_ProcStepsType',!!allowed);
    if(type && !allowed?.has(type))fail('GTS_ProcStepsType','group');
    const colorant=get('GTS_ProcStepsColorant',group==='PlateMaking'&&!!type&&!!allowed?.has(type));
    if(colorant==='None'||colorant==='All')fail('GTS_ProcStepsColorant','reserved');
    if(model.resolve(e.GTS_ProcStepsColorants)!=null)fail('GTS_ProcStepsColorants','unknown-key');
    return {group,...(type?{type}:{}),...(colorant?{colorant}:{}),issues};
}
