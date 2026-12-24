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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import {decodePdfEmbeddedStreamData} from '../filters/pdfEmbeddedStreamData.js';
import {isPdfDict,isPdfName,isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {pdfProcessingStep} from './pdfProcessingSteps.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {PdfDocumentModel} from './pdfDocumentModel.js';

export type PdfPrintResource = {
    owner:{kind:'ref';objectNumber:number;generationNumber:number};
    path?:readonly (string|number)[];
    kind:'opi'|'screen'|'mask'|'inks'|'step';
    /** A closed ink list is supplied only for a known output device. */
    colorants?:readonly string[];
};
const process=new Set(['Cyan','Magenta','Yellow','Black']);
const components=new Set([...process,'Red','Green','Blue','Gray']);
const keywords=new Set(['Type','HalftoneType','HalftoneName','Default']);
const positive=(x:PdfValue | undefined):x is number=>typeof x==='number'&&Number.isSafeInteger(x)&&x>0;
const entries=(v:PdfValue | undefined)=>isPdfStream(v)?v.dict.entries:isPdfDict(v)?v.entries:undefined;

export function inspectPdfPrintResource(model:PdfDocumentModel,item:PdfPrintResource){
    const resolve=(v:PdfValue | undefined)=>model.resolve(v);
    const version=Number(effectivePdfVersion(model));
    const issues:{field:string;reason:string}[]=[];
    function fail(field:string,reason:string){issues.push({field,reason})}
    const name=(value:PdfValue | undefined)=>pdfNameValue(resolve(value));
    const array=(value:PdfValue | undefined,limit:number)=>{
        const list=resolve(value);
        if(Array.isArray(list)&&list.length<=limit)return list.map(resolve);
        return undefined;
    };
    function proxy(raw:PdfValue | undefined){
        const o=resolve(raw);
        if(o==null)return;
        if(!isPdfDict(o))return fail('OPI','type');
        const keys=Object.keys(o.entries);
        const key=keys[0];
        if(keys.length!==1 || (key!=='1.3' && key!=='2.0'))return fail('OPI','version');
        const descriptor=resolve(o.entries[key]);
        if(!isPdfDict(descriptor))return fail('OPI','type');
        const e=descriptor.entries;
        if(resolve(e.Version)!==Number(key))fail('Version','value');
        const file=resolve(e.F);
        if(typeof file!=='string' && !isPdfDict(file))fail('F',file==null?'missing-required':'type');
        if(key==='1.3'){
            const rawColor=resolve(e.Color);
            const color=rawColor==null?[0,0,0,1,'Black']:array(e.Color,5);
            if(color?.length!==5 || typeof color[4]!=='string' ||
                !color.slice(0,4).every(x=>typeof x==='number'&&Number.isFinite(x)&&x>=0&&x<=1))fail('Color','tuple');
            return {edition:key,color,origin:rawColor==null?'default':'local'};
        }
        const size=array(e.Size,2),crop=array(e.CropRect,4);
        if(resolve(e.Size)!=null){
            if(!size || size.length!==2 || !size.every(n=>typeof n==='number'&&Number.isFinite(n)&&n>0))fail('Size','dimensions');
            if(resolve(e.CropRect)==null)fail('CropRect','missing-required');
        }
        if(resolve(e.CropRect)!=null){
            if(!crop || crop.length!==4 || !crop.every(Number.isFinite))fail('CropRect','type');
            if(resolve(e.Size)==null)fail('Size','missing-required');
        }
        return {edition:key,size,crop};
    }
    function screen(spec:PdfValue | undefined,component?:string) {
        const raw=resolve(spec);
        const e=entries(raw);
        const type=resolve(e?.HalftoneType);
        if(!e || (!component&&type===5))return fail(component??'HalftoneType','type');
        if(type===1?!isPdfDict(raw):typeof type!=='number'||![6,10,16].includes(type)||!isPdfStream(raw)||!isPdfRef(spec))return fail(component??'HalftoneType','type');
        const transfer=resolve(e.TransferFunction);
        const functionType=isPdfStream(transfer) ? resolve(transfer.dict.entries.FunctionType)
            : isPdfDict(transfer) ? resolve(transfer.entries.FunctionType) : undefined;
        if(component && transfer==null)fail('TransferFunction','missing-required');
        if(transfer!=null && !(isPdfName(transfer)&&transfer.value==='Identity' ||
            isPdfStream(transfer)&&isPdfRef(e.TransferFunction)&&(functionType===0 || functionType===4) ||
            isPdfDict(transfer)&&(functionType===2 || functionType===3)))fail('TransferFunction','function');
        const basic={component,type,transfer:transfer!=null};
        if(type!==16 || !isPdfStream(raw))return basic;
        if(version<1.3)fail('HalftoneType','version');
        const w=resolve(e.Width),h=resolve(e.Height),x=resolve(e.Width2),y=resolve(e.Height2);
        if(!positive(w)||!positive(h))return fail('Width','dimensions');
        let secondary=0;
        if(x!=null || y!=null){
            if(!positive(x))return fail('Width2',x==null?'missing-required':'dimensions');
            if(!positive(y))return fail('Height2',y==null?'missing-required':'dimensions');
            secondary=x*y;
        }
        // Both threshold rectangles contain big-endian 16-bit samples.
        const bytes=2*(w*h+secondary);
        const dl=resolve(e.DL);
        if(!Number.isSafeInteger(bytes) || dl!=null && (dl!==bytes || version<1.5))fail('DL',version<1.5?'version':'dimensions');
        if(resolve(e.F)==null){
            try {
                if(decodePdfEmbeddedStreamData(model.objects,raw).length!==bytes)fail('Length','threshold-data');
            }catch{fail('Length','threshold-data')}
        }
        return {...basic,bytes,declared:dl,external:resolve(e.F)!=null};
    }
    function screens(spec:PdfValue | undefined){
        const raw=resolve(spec);
        if(!isPdfDict(raw)||resolve(raw.entries.HalftoneType)!==5)return [screen(spec)];
        const list=[screen(raw.entries.Default,'Default')];
        const keys=Object.keys(raw.entries).filter(key=>!keywords.has(key));
        for(const key of keys){
            if(item.colorants && !components.has(key) && !item.colorants.includes(key)){
                fail(key,'unknown-ink');
                continue;
            }
            list.push(screen(raw.entries[key],key));
        }
        return list;
    }
    function inks(value:PdfValue | undefined){
        const space=array(value,5);
        if(!space || name(space[0])!=='DeviceN')return fail('ColorSpace','type');
        const names=array(space[1],256)?.map(name);
        if(!names?.length || names.some(n=>!n))return fail('Names','type');
        const attrs=resolve(space[4]);
        if(attrs!=null && !isPdfDict(attrs))return fail('Attributes','type');
        const e=attrs?.entries??{};
        const channels=name(e.Subtype)==='NChannel';
        if(channels && version<1.6)fail('Subtype','version');
        const colorants=resolve(e.Colorants),plates=resolve(e.Process);
        if(plates!=null && (!isPdfDict(plates)||version<1.6))fail('Process',version<1.6?'version':'type');
        if(colorants!=null && !isPdfDict(colorants))fail('Colorants','type');
        const custom=array(isPdfDict(plates) ? plates.entries.Components : undefined,256)?.map(name);
        const processInks=custom?.length?new Set(custom):process;
        const spots=names.filter(n=>n!=='None' && !processInks.has(n));
        if(channels){
            if(names.some(n=>processInks.has(n))&&plates==null)fail('Process','missing-required');
            if(spots.length&&colorants==null)fail('Colorants','missing-required');
            if(colorants)for(const ink of spots){
                const separation=array(isPdfDict(colorants) && ink ? colorants.entries[ink] : undefined,4);
                if(!separation || name(separation[0])!=='Separation' || name(separation[1])!==ink)fail('Colorants','separation');
            }
        }
        return {channels,names,spots};
    }
    function mask(value:PdfValue | undefined){
        const e=entries(resolve(value));
        const group=resolve(e?.G);
        const mode=name(e?.S);
        if(!e || mode!=='Luminosity'&&mode!=='Alpha')return fail('S','value');
        if(group==null)return fail('G','missing-required');
        if(!isPdfRef(e.G) || !isPdfStream(group) || name(group.dict.entries.Subtype)!=='Form')return fail('G','type');
        const layer=resolve(group.dict.entries.Group);
        if(!isPdfDict(layer)||name(layer.entries.S)!=='Transparency')return fail('G','group');
        if(mode==='Luminosity'&&resolve(layer.entries.CS)==null)fail('G','blending-space');
        return {mode,group:e.G,space:name(layer.entries.CS)};
    }
    let raw:PdfValue | undefined=item.owner;
    for(const part of item.path??[]){
        const value=resolve(raw);
        if (Array.isArray(value)) {
            const index=Number(part);
            if(!Number.isSafeInteger(index) || String(index)!==String(part) || !Object.hasOwn(value,index)){fail(String(part),'path');break}
            raw=value[index];
        } else {
            const e=entries(value);
            if(!e || !Object.hasOwn(e,part)){fail(String(part),'path');break}
            raw=e[part];
        }
    }
    if(item.kind==='step' && !issues.length){
        const detail=pdfProcessingStep(model,raw);
        return {version,detail,issues:detail?.issues??[]};
    }
    const detail=issues.length?undefined:item.kind==='opi'?proxy(entries(resolve(raw))?.OPI):
        item.kind==='screen'?screens(raw):item.kind==='inks'?inks(raw):mask(raw);
    return {version,detail,issues};
}
export function checkPdfPrintResources(model:PdfDocumentModel,items:readonly PdfPrintResource[]){
    for(const item of items){
        const [first]=inspectPdfPrintResource(model,item).issues;
        if(first)throw Object.assign(new Error('Invalid print resource /'+first.field),
            {code:'pdf-print.'+first.reason,detail:{item,...first}});
    }
}
