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
const positive=(x:unknown)=>Number.isSafeInteger(x)&&Number(x)>0;
const entries=(v:any)=>isPdfStream(v)?v.dict.entries:isPdfDict(v)?v.entries:Array.isArray(v)?v:undefined;

export function inspectPdfPrintResource(model:PdfDocumentModel,item:PdfPrintResource){
    const resolve=(v:unknown)=>model.resolve(v);
    const version=Number(effectivePdfVersion(model));
    const issues:{field:string;reason:string}[]=[];
    function fail(field:string,reason:string){issues.push({field,reason})}
    const name=(value:unknown)=>pdfNameValue(resolve(value));
    const array=(value:unknown,limit:number)=>{
        const list=resolve(value);
        if(Array.isArray(list)&&list.length<=limit)return list.map(resolve);
    };
    function proxy(raw:unknown){
        const o=resolve(raw);
        if(o==null)return;
        if(!isPdfDict(o))return fail('OPI','type');
        const keys=Object.keys(o.entries);
        const key=keys[0]!;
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
                !color.slice(0,4).every(x=>Number.isFinite(x)&&(x as number)>=0&&(x as number)<=1))fail('Color','tuple');
            return {edition:key,color,origin:rawColor==null?'default':'local'};
        }
        const size=array(e.Size,2),crop=array(e.CropRect,4);
        if(resolve(e.Size)!=null){
            if(!size || size.length!==2 || !size.every(n=>Number.isFinite(n)&&(n as number)>0))fail('Size','dimensions');
            if(resolve(e.CropRect)==null)fail('CropRect','missing-required');
        }
        if(resolve(e.CropRect)!=null){
            if(!crop || crop.length!==4 || !crop.every(Number.isFinite))fail('CropRect','type');
            if(resolve(e.Size)==null)fail('Size','missing-required');
        }
        return {edition:key,size,crop};
    }
    function screen(spec:unknown,component?:string) {
        const raw=resolve(spec);
        const e=entries(raw);
        const type=resolve((e as Record<string, PdfValue>)?.HalftoneType);
        if(!e || (!component&&type===5))return fail(component??'HalftoneType','type');
        if(type===1?!isPdfDict(raw):![6,10,16].includes(type as number)||!isPdfStream(raw)||!isPdfRef(spec))return fail(component??'HalftoneType','type');
        const transfer=resolve((e as Record<string, PdfValue>).TransferFunction);
        if(component && transfer==null)fail('TransferFunction','missing-required');
        if(transfer!=null && !(isPdfName(transfer)&&transfer.value==='Identity' ||
            isPdfStream(transfer)&&isPdfRef((e as Record<string, PdfValue>).TransferFunction)&&[0,4].includes(resolve(transfer.dict.entries.FunctionType) as number) ||
            isPdfDict(transfer)&&[2,3].includes(resolve(transfer.entries.FunctionType) as number)))fail('TransferFunction','function');
        const basic={component,type,transfer:transfer!=null};
        if(type!==16)return basic;
        if(version<1.3)fail('HalftoneType','version');
        const w=resolve((e as Record<string, PdfValue>).Width),h=resolve((e as Record<string, PdfValue>).Height),x=resolve((e as Record<string, PdfValue>).Width2),y=resolve((e as Record<string, PdfValue>).Height2);
        if(!positive(w)||!positive(h))return fail('Width','dimensions');
        if(x!=null || y!=null){
            if(!positive(x))return fail('Width2',x==null?'missing-required':'dimensions');
            if(!positive(y))return fail('Height2',y==null?'missing-required':'dimensions');
        }
        // Both threshold rectangles contain big-endian 16-bit samples.
        const bytes=2*((w as number)*(h as number)+((x??0) as number)*((y??0) as number));
        const dl=resolve((e as Record<string, PdfValue>).DL);
        if(!Number.isSafeInteger(bytes) || dl!=null && (dl!==bytes || version<1.5))fail('DL',version<1.5?'version':'dimensions');
        if(resolve((e as Record<string, PdfValue>).F)==null){
            try {
                if(decodePdfEmbeddedStreamData(model.objects,raw as Parameters<typeof decodePdfEmbeddedStreamData>[1]).length!==bytes)fail('Length','threshold-data');
            }catch{fail('Length','threshold-data')}
        }
        return {...basic,bytes,declared:dl,external:resolve((e as Record<string, PdfValue>).F)!=null};
    }
    function screens(spec:unknown){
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
    function inks(value:unknown){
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
        const custom=array((plates as { entries: Record<string, any> })?.entries?.Components,256)?.map(name);
        const processInks=custom?.length?new Set(custom):process;
        const spots=names.filter(n=>n!=='None' && !processInks.has(n));
        if(channels){
            if(names.some(n=>processInks.has(n))&&plates==null)fail('Process','missing-required');
            if(spots.length&&colorants==null)fail('Colorants','missing-required');
            if(colorants)for(const ink of spots){
                const separation=array((colorants as { entries: Record<string, any> }).entries?.[ink!],4);
                if(!separation || name(separation[0])!=='Separation' || name(separation[1])!==ink)fail('Colorants','separation');
            }
        }
        return {channels,names,spots};
    }
    function mask(value:unknown){
        const e=entries(resolve(value));
        const group=resolve((e as Record<string, PdfValue>)?.G);
        const mode=name((e as Record<string, PdfValue>)?.S);
        if(mode!=='Luminosity'&&mode!=='Alpha')return fail('S','value');
        if(group==null)return fail('G','missing-required');
        if(!isPdfRef((e! as Record<string, PdfValue>).G) || !isPdfStream(group) || name(group.dict.entries.Subtype)!=='Form')return fail('G','type');
        const layer=resolve(group.dict.entries.Group);
        if(!isPdfDict(layer)||name(layer.entries.S)!=='Transparency')return fail('G','group');
        if(mode==='Luminosity'&&resolve(layer.entries.CS)==null)fail('G','blending-space');
        return {mode,group:(e! as Record<string, PdfValue>).G,space:name(layer.entries.CS)};
    }
    let raw:unknown=item.owner;
    for(const part of item.path??[]){
        const e=entries(resolve(raw));
        if(!e || !Object.hasOwn(e,part)){fail(String(part),'path');break}
        raw=(e as Record<string, unknown>)[part];
    }
    if(item.kind==='step' && !issues.length){
        const detail=pdfProcessingStep(model,raw);
        return {version,detail,issues:detail?.issues??[]};
    }
    const detail=issues.length?undefined:item.kind==='opi'?proxy((entries(resolve(raw)) as Record<string, PdfValue>)?.OPI):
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
