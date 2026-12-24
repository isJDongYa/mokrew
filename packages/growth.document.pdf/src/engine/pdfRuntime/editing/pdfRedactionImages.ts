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
import type { PdfMatrix } from '../pdfTypes.js';
import type { PdfDictValue, PdfPageModel, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { deflateSync } from 'node:zlib';
import { createPdfColorContext } from '../content/pdfStreamContexts.js';
import { resolvePdfImageColorSpace } from '../color/pdfColorspaces.js';
import { decodePdfDctData } from '../codec/pdfDct.js';
import { canonicalPdfStreamFilterName, decodePdfStreamData } from '../filters/pdfFilters.js';
import { multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfPageUserSpaceTransform } from '../geometry/pdfPageGeometry.js';
import { pdfImageComponentCount, isPdfImageBitsPerComponent } from '../image/pdfImageSamples.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, isPdfName, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { boxPolygon, covers, overlaps, point, type Polygon } from './pdfRedactionCoverage.js';
import { collectPdfImageUses, imageBounds, imageOwnershipError } from './pdfRedactionImageUses.js';
import { pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { jpegDimensions } from './pdfImageReplacement.js';

type Bounds = [number,number,number,number];
type Mark = {id:string; polygons:Polygon[]};
type Selection = {id:string; shape:Polygon; hit?:boolean};
type Placement = ReturnType<typeof collectPdfImageUses>['uses'][number] & {selections:Selection[]; inverse?:PdfMatrix};
type ImageGroup = {ref:PdfRefValue; group:Placement[]; parents:Set<PdfDictValue>};
type MaskKind = 'soft'|'stencil';
type Dimensions = [number,number];
type MaskGroup = ImageGroup & {kind:MaskKind; sizes:Dimensions[]};
type Scanline = (row:number,start:number,end:number) => void;
type Layout = ReturnType<typeof decodeLayout>;

const formatError = () => new Error('The hit PDF image uses an unsupported pixel encoding, mask or alternate image. No copy was created.');
const selectionError = () => new Error('The selected samples also appear in a shared PDF image placement outside the selected marks. No copy was created.');
const key = (ref: PdfValue) => isPdfRef(ref) ? objectKey(ref.objectNumber,ref.generationNumber) : '';
const maxPixels = 24_000_000;
const box: Bounds = [0,0,1,1];
const prohibited = ['StructParent','Metadata','OPI','AF','ID','PieceInfo'];

function inverse([a,b,c,d,x,y]: PdfMatrix) {
    const det = a*d-b*c;
    if (!Number.isFinite(det) || det===0) throw imageOwnershipError();
    const inv:PdfMatrix = [d/det,-b/det,-c/det,a/det,(c*y-d*x)/det,(b*x-a*y)/det];
    if (!inv.every(Number.isFinite)) throw imageOwnershipError();
    return inv;
}

function clipAxis(polygon: [number, number][], axis: 0 | 1, value: number, keepUpper: boolean) {
    if (!Number.isFinite(value) || !polygon.length) return polygon;
    const result: [number, number][] = [];
    const inside = (p: [number, number]) => keepUpper ? p[axis]>=value : p[axis]<=value;
    for (const [i,b] of polygon.entries()) {
        const a = polygon[(i+polygon.length-1)%polygon.length];
        if (!a) throw imageOwnershipError();
        const prev = inside(a), next = inside(b);
        if (prev!==next) {
            const fraction = (value-a[axis])/(b[axis]-a[axis]);
            const intersection: [number, number] = [a[0]+fraction*(b[0]-a[0]),a[1]+fraction*(b[1]-a[1])];
            intersection[axis] = value;
            result.push(intersection);
        }
        if (next) result.push(b);
    }
    return result;
}

function clipBounds(polygon: Polygon,[l,b,r,t]: Bounds) {
    if (!(l<r && b<t)) return [];
    return clipAxis(clipAxis(clipAxis(clipAxis(polygon,0,l,true),0,r,false),1,b,true),1,t,false);
}

function localPixels(use: Placement, worldShape: Polygon) {
    const clipped = clipBounds(worldShape,use.visible);
    if (clipped.length<3) return [];
    const transform=use.inverse ?? inverse(use.matrix);
    return clipBounds(clipped.map(p=>point(transform,p)),box);
}

function scanRows(polygon: [number, number][], width: number, height: number, write: Scanline) {
    if (polygon.length<3) return;
    const snap = (value: number) => Math.abs(value-Math.round(value))<1e-8 ? Math.round(value) : value;
    const pixels = polygon.map<[number, number]>(([x,y])=>[snap(x*width),snap((1-y)*height)]);
    const [,top,,bottom]=imageBounds(pixels);
    for (let row=Math.max(0,Math.floor(top));row<Math.min(height,Math.ceil(bottom));row+=1) {
        const band=clipAxis(clipAxis(pixels,1,row,true),1,row+1,false);
        if (band.length<3) continue;
        const firstPoint=band[0];
        if (!firstPoint) throw imageOwnershipError();
        const [x,y] = firstPoint;
        const area=band.reduce((sum,[a,b],index: number)=>{
            const next=band[(index+1)%band.length];
            if(!next) throw imageOwnershipError();
            const [c,d]=next;
            return sum+(a-x)*(d-y)-(b-y)*(c-x);
        },0);
        if (Math.abs(area)<1e-12) continue;
        const [left,,right]=imageBounds(band);
        const first=Math.max(0,Math.floor(snap(left)));
        const last=Math.min(width,Math.ceil(snap(right)));
        if (first<last) write(row,first,last);
    }
}

function decodeSamples(stream: PdfStreamValue, entries: PdfDictValue['entries'], codecs: string[], components: number, width: number, height: number, depth: number, stride: number) {
    const limit = { limits:{ maxDecodedBytes:Math.max(stride*height*2,stream.data.length) } };
    if (!codecs.includes('DCTDecode')) return decodePdfStreamData(stream.data,{ kind:'dict',entries },limit);
    if (codecs.at(-1)!=='DCTDecode' || codecs.indexOf('DCTDecode')!==codecs.length-1
        || depth!==8 || ![1,3].includes(components)) throw formatError();
    const params = Array.isArray(entries.DecodeParms) ? entries.DecodeParms : [entries.DecodeParms];
    const last = params[codecs.length-1];
    const transform = isPdfDict(last) ? last.entries.ColorTransform : undefined;
    if (transform!==undefined && transform!==0 && transform!==1) throw formatError();
    let input=stream.data;
    if (codecs.length>1) {
        if(!Array.isArray(entries.Filter)) throw formatError();
        const prefix=params.slice(0,-1);
        const filter: PdfDictValue['entries']={...entries,Filter:entries.Filter.slice(0,-1)};
        if(prefix.every(value=>value!==undefined)) filter.DecodeParms=prefix;
        else throw formatError();
        input=decodePdfStreamData(stream.data,{kind:'dict',entries:filter},limit);
    }
    const header=jpegDimensions(input);
    if (header.width!==width || header.height!==height || header.components!==components) throw formatError();
    return decodePdfDctData(input, stride * height, transform ?? null);
}

function decodeLayout(model: PdfDocumentModel, stream: PdfStreamValue, uses: Placement[], role: MaskKind | undefined) {
    const entries=stream.dict.entries;
    const read=(label: string)=>model.resolve(entries[label]);
    const oc=read('OC');
    if (entries.OC!==undefined && (!isPdfDict(oc) || !['OCG','OCMD'].includes(pdfNameValue(oc.entries.Type) ?? ''))) throw formatError();
    if (prohibited.some(label=>read(label)!==undefined) || read('Interpolate')===true || read('F')!==undefined
        || read('FFilter')!==undefined || read('FDecodeParms')!==undefined
        || read('SMaskInData') && read('SMaskInData')!==0) throw formatError();
    const stencil=read('ImageMask')===true;
    if (role==='soft' && stencil || role==='stencil' && !stencil) throw formatError();
    const width=read('Width');
    const height=read('Height');
    const depth=read('BitsPerComponent') ?? (stencil ? 1 : undefined);
    if (typeof width!=='number' || typeof height!=='number' || typeof depth!=='number' || !Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width<=0 || height<=0
        || width*height>maxPixels || !isPdfImageBitsPerComponent(depth) || stencil && depth!==1) throw formatError();
    const rawColor=read('ColorSpace');
    const context=createPdfColorContext(model.objects);
    const componentCount = (resource: PdfDictValue) => {
        let color=resolvePdfImageColorSpace(context,rawColor);
        if (!color && isPdfName(rawColor)) {
            const mapping=model.resolve(resource?.entries?.ColorSpace);
            if (isPdfDict(mapping)) color=resolvePdfImageColorSpace(context,mapping.entries[rawColor.value]);
        }
        return color ? pdfImageComponentCount(color) : undefined;
    };
    const first=uses[0];
    if(!first) throw formatError();
    const components=stencil ? 1 : componentCount(first.resources);
    if (components===undefined || !Number.isInteger(components) || components<1 || components>8 || role==='soft' && components!==1
        || !stencil && uses.some(use=>componentCount(use.resources)!==components)) throw formatError();
    const filters=read('Filter');
    const names=Array.isArray(filters) ? filters.map(value=>model.resolve(value)) : filters;
    if (names!==undefined && !(Array.isArray(names) ? names.every(isPdfName) : isPdfName(names))) throw formatError();
    if (entries.DecodeParms!==undefined && entries.DP!==undefined) throw formatError();
    const rawParams=read('DecodeParms') ?? read('DP');
    const resolveParams = (raw: PdfValue): PdfValue => {
        const value=model.resolve(raw);
        return isPdfDict(value) ? { kind:'dict',entries:Object.fromEntries(Object.entries(value.entries)
            .map(([field,value])=>[field,model.resolve(value)])) } : value;
    };
    const params=Array.isArray(rawParams) ? rawParams.map(resolveParams) : rawParams===undefined ? undefined : resolveParams(rawParams);
    const codecs=(Array.isArray(names) ? names : names===undefined ? [] : [names]).map(value=>{
        if (!isPdfName(value)) throw formatError();
        return canonicalPdfStreamFilterName(value.value);
    });
    if (codecs.some(codec=>codec==='JPXDecode' || codec==='JBIG2Decode')) throw formatError();
    for (const [index,entry] of (Array.isArray(params) ? params : [params]).entries()) {
        const parms=isPdfDict(entry) ? entry.entries : undefined;
        const predictor=parms?.Predictor ?? 1;
        if (predictor===1) continue;
        if (!parms || typeof predictor!=='number' || !['FlateDecode','LZWDecode','BrotliDecode'].includes(codecs[index] ?? '') || ![2,10,11,12,13,14,15].includes(predictor)
            || (parms.Columns??1)!==width || (parms.Colors??1)!==components || (parms.BitsPerComponent??8)!==depth) throw formatError();
    }
    const stride=Math.ceil(width*depth*components/8);
    const adjusted: PdfDictValue['entries']=Object.fromEntries(Object.entries(entries).map(([field,value])=>[field,model.resolve(value)]));
    if (names!==undefined) adjusted.Filter=names;
    if (params!==undefined) adjusted.DecodeParms=params;
    delete adjusted.DP;
    const encoded=decodeSamples(stream,adjusted,codecs,components,width,height,depth,stride);
    if (encoded.length!==stride*height) throw formatError();
    let fill=0;
    if (stencil || role==='soft') {
        const mapping=read('Decode') ?? [0,1];
        if (!Array.isArray(mapping) || mapping.length!==2 || !mapping.includes(0) || !mapping.includes(1)) throw formatError();
        const target=stencil?1:0;
        if (mapping[1]===target) fill=255;
    }
    if (role && (read('SMask')!==undefined || read('Mask')!==undefined || entries.Alternates!==undefined)) throw formatError();
    return { width,height,depth,stride,components,fill,entries,encoded };
}

function paintPixels(use: Placement, width: number, height: number, callback: Scanline) {
    for (const { shape } of use.selections) scanRows(shape,width,height,callback);
}

function rasterPlan(layout: Layout, uses: Placement[], recordHits: boolean, sizes?: Dimensions[]) {
    const { width,height }=layout;
    const erase=new Uint8Array(width*height);
    for (const use of uses) for (const selection of use.selections) scanRows(selection.shape,width,height,(row,start,end)=>{
        erase.fill(1,row*width+start,row*width+end);
        if (recordHits) selection.hit=true;
    });
    if (!erase.some(Boolean)) throw imageOwnershipError();
    const authorized=new Uint8Array(width*height);
    const requiresFullFootprint=sizes?.some(([w,h])=>w!==width || h!==height);
    let observed=0;
    for (const use of uses) {
        const footprint=boxPolygon(box).map(p=>point(use.matrix,p));
        const visible=localPixels(use,footprint);
        if (visible.length<3) continue;
        const authorizedUse=use.selections.length>0;
        if (authorizedUse) {
            authorized.fill(0);
            paintPixels(use,width,height,(row,start,end)=>authorized.fill(1,row*width+start,row*width+end));
        }
        scanRows(visible,width,height,(row,start,end)=>{
            observed+=end-start;
            if (observed>120_000_000) throw imageOwnershipError();
            for (let x=row*width+start;x<row*width+end;x+=1) {
                if (!erase[x]) continue;
                if (!authorizedUse || !authorized[x]) throw selectionError();
                if (requiresFullFootprint) {
                    const column=x-row*width;
                    const footprint=clipBounds(visible,[column/width,1-(row+1)/height,(column+1)/width,1-row/height]);
                    if (!use.selections.some(selection=>covers(selection.shape,footprint))) throw selectionError();
                }
            }
        });
    }
    return erase;
}

function rewriteImage(layout: Layout, erase: Uint8Array<ArrayBuffer>) {
    const { encoded,width,height,depth,components,stride,fill,entries }=layout;
    const bytes=Buffer.from(encoded);
    const bits=depth*components;
    for (let y=0;y<height;y+=1) for (let x=0;x<width;) {
        if (!erase[y*width+x]) { x+=1; continue; }
        const start=x;
        do x+=1; while (x<width&&erase[y*width+x]);
        const first=start*bits;
        const limit=x*bits;
        const address=y*stride;
        let offset=first;
        while (offset<limit && offset%8) {
            const flag=128>>(offset%8);
            const byte=address+(offset>>3);
            const sample=bytes[byte];
            if(sample===undefined) throw formatError();
            bytes[byte]=fill ? sample|flag : sample&~flag;
            offset+=1;
        }
        const full=limit-(limit%8);
        if (full>offset) bytes.fill(fill,address+(offset>>3),address+(full>>3));
        for (offset=Math.max(offset,full);offset<limit;offset+=1) {
            const flag=128>>(offset%8);
            const byte=address+(offset>>3);
            const sample=bytes[byte];
            if(sample===undefined) throw formatError();
            bytes[byte]=fill ? sample|flag : sample&~flag;
        }
    }
    const { Length,Filter,DecodeParms,DP,...retained }=entries;
    return pdfStream(deflateSync(bytes),{ ...retained,Filter:pdfName('FlateDecode') });
}

export function preparePdfImageRedaction(model: PdfDocumentModel, pages: readonly PdfPageModel[], marksByPage: ReadonlyMap<number,Mark[]>) {
    if (!pages.some(page=>marksByPage.has(page.pageNumber) && page.resources?.entries.XObject!==undefined)) return undefined;
    const { uses,assertOwner }=collectPdfImageUses(model,pages);
    const candidates=new Map<PdfStreamValue,Placement[]>();
    for (const placement of uses) {
        const use:Placement={...placement,selections:[]};
        const entries=marksByPage.get(use.page) ?? [];
        const frame=boxPolygon(box).map(p=>point(use.matrix,p));
        if (entries.some(entry=>entry.polygons.some(p=>overlaps(p,frame)))) {
            use.inverse=inverse(use.matrix);
            for (const entry of entries) for (const polygon of entry.polygons) {
                const shape=localPixels(use,polygon);
                if (shape.length>=3) use.selections.push({ id:entry.id,shape });
            }
        }
        const bucket=candidates.get(use.target) ?? [];
        bucket.push(use);
        candidates.set(use.target,bucket);
    }
    const changes: {ref:PdfRefValue; value:PdfStreamValue}[]=[];
    const masks=new Map<PdfStreamValue,MaskGroup>();
    const verified=new Map<string,Placement[]>();
    let images=0;
    let totalPixels=0;
    const update=(ref: PdfRefValue,target: PdfStreamValue,group: Placement[],kind: MaskKind | undefined,sizes?: Dimensions[]) => {
        const layout=decodeLayout(model,target,group,kind);
        totalPixels+=layout.width*layout.height;
        if (totalPixels>maxPixels) throw formatError();
        changes.push({ ref,value:rewriteImage(layout,rasterPlan(layout,group,!kind,sizes)) });
    };
    const alternatives=new Map<PdfStreamValue,ImageGroup>();
    const collectMasks=(target: PdfStreamValue,group: Placement[])=> {
        for (const [entry,kind] of [['SMask','soft'],['Mask','stencil']] as const) {
            const source=target.dict.entries[entry];
            const child=model.resolve(source);
            if (child===undefined || entry==='Mask'&&Array.isArray(child) || pdfNameValue(child)==='None') continue;
            if (!isPdfRef(source) || !isPdfStream(child) || child===target || model.objects.get(key(source))?.value!==child) throw formatError();
            const association:MaskGroup=masks.get(child) ?? { ref:source,kind,group:[], parents:new Set<PdfDictValue>(), sizes:[] };
            if (association.kind!==kind || key(source)!==key(association.ref)) throw formatError();
            association.group.push(...group);
            association.parents.add(target.dict);
            const width=model.resolve(target.dict.entries.Width),height=model.resolve(target.dict.entries.Height);
            if(typeof width!=='number'||typeof height!=='number') throw formatError();
            association.sizes.push([width,height]);
            masks.set(child,association);
        }
    };
    for (const [target,group] of candidates) {
        const selected=group.find(use=>use.selections.length);
        if (!selected) continue;
        const ref=selected.ref;
        if (!isPdfRef(ref) || model.objects.get(key(ref))?.value!==target || group.some(use=>key(use.ref)!==key(ref))) throw imageOwnershipError();
        assertOwner(target);
        for (const use of group) use.inverse ??= inverse(use.matrix);
        update(ref,target,group,undefined);
        images+=1;
        verified.set(key(ref),group);
        collectMasks(target,group);
        if (target.dict.entries.Alternates===undefined) continue;
        const variants=model.resolve(target.dict.entries.Alternates);
        if (!Array.isArray(variants) || variants.length>128) throw formatError();
        for (const raw of variants) {
            const item=model.resolve(raw);
            if (!isPdfDict(item)) throw formatError();
            const variantRef=item?.entries?.Image;
            const variant=model.resolve(variantRef);
            if (!isPdfRef(variantRef) || !isPdfStream(variant) || variant===target ||
                pdfNameValue(variant.dict.entries.Subtype)!=='Image' || variant.dict.entries.Alternates!==undefined ||
                model.objects.get(key(variantRef))?.value!==variant) throw formatError();
            const association:ImageGroup=alternatives.get(variant) ?? {ref:variantRef,parents:new Set<PdfDictValue>(),group:[]};
            if (key(variantRef)!==key(association.ref)) throw imageOwnershipError();
            if (!association.parents.has(target.dict)) {
                association.parents.add(target.dict);
                association.group.push(...group);
            }
            alternatives.set(variant,association);
        }
    }
    for (const [variant,{ref,parents,group}] of alternatives) {
        assertOwner(variant,undefined,parents);
        update(ref,variant,group,undefined);
        collectMasks(variant,group);
    }
    for (const [target,{ ref,kind,group,parents,sizes }] of masks) {
        assertOwner(target,parents);
        update(ref,target,group,kind,sizes);
    }
    const byRegion=new Map<string,{imageMasks:number;alternateImages:number}>();
    // Count resources once per polygon even if the same soft mask is
    // referenced by both the screen image and a print alternative.
    for (const [field,resources] of [['imageMasks',masks],['alternateImages',alternatives]] as const) {
        for (const {group} of resources.values()) {
            const ids=new Set(group.flatMap(use=>use.selections.filter(s=>s.hit).map(s=>s.id)));
            for (const id of ids) {
                const counts=byRegion.get(id) ?? {imageMasks:0,alternateImages:0};
                counts[field]++;
                byRegion.set(id,counts);
            }
        }
    }
    return {
        changes, images, masks:masks.size, alternates:alternatives.size,
        details(id: string) { return byRegion.get(id); },
        matches(page: PdfPageModel,ref: PdfRefValue,ctm: PdfMatrix) {
            const group=verified.get(key(ref));
            if (!group) return undefined;
            const matrix=pdfPageUserSpaceTransform(page);
            const placements=group.filter(use=>use.page===page.pageNumber
                && multiplyPdfMatrix(matrix,use.matrix).every((n,i)=>Math.abs(n-(ctm[i] ?? NaN))<1e-6));
            return placements.length ? new Set(placements.flatMap(use=>use.selections.filter(selection=>selection.hit).map(selection=>selection.id))) : undefined;
        },
    };
}
