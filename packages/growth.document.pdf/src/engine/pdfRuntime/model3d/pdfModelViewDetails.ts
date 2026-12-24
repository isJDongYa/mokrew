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
import { optionalField, numbers } from '@mokrew/contracts/field-values';
import {usesPdfMember} from '../document/pdfFieldUse.js';
import {createHash} from 'node:crypto';
import {decodePdfStreamData} from '../filters/pdfFilters.js';
import {pdfNameValue,pdfNumberArray,pdfNumericValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfStructureRefKey,pdfStructureResolvedArray,pdfStructureResolvedDict,pdfStructureResolvedValue,
    pdfStructureStringValue} from '../document/pdfDocumentStructureHelpers.js';
import type {Vector3} from './pdfModelGeometry.js';

export type ModelCut = {center:Vector3; orientation:[number|null,number|null,number|null];
    planeVisible:boolean; planeOpacity:number; planeColor:Vector3; intersectionVisible:boolean; intersectionColor:Vector3;
    showClipped:boolean; capSection:boolean};
export type ModelRenderMode = {type:string; edgeColor?:Vector3; faceColor?:Vector3; opacity?:number; crease?:number};
export type ModelMeasure = {type:string; objectRef?:string; label?:string; anchor1:Vector3; anchor2?:Vector3; anchor3?:Vector3; anchor4?:Vector3;
    anchorNormal?:Vector3; direction1?:Vector3; direction2?:Vector3; node1?:string; node2?:string; textPosition:Vector3;
    textX?:Vector3; textY?:Vector3; textSize:number; color:Vector3; value?:number; units?:string; precision:number;
    suffix?:string; extensionLength:number; degrees:boolean; radius:boolean; showCircle:boolean; projectionRef?:string};
type ReaderDocument = Parameters<typeof pdfStructureResolvedValue>[0];
type ReaderObject = Parameters<typeof pdfStructureResolvedValue>[1];

function compact<T extends object>(value:T):T {
    for (const key in value) {
        if (value[key] == null) delete value[key];
    }
    return value;
}
const reference = (value:ReaderObject) => isPdfRef(value) ? pdfStructureRefKey(value) : undefined;
const vector = (value:unknown):Vector3|undefined => {
    if (!numbers(value) || value.length!==3) return;
    const [x,y,z]=value;
    return x!==undefined && y!==undefined && z!==undefined ? [x,y,z] : undefined;
};
const componentColor = (value:unknown):Vector3|undefined => {
    const rgb=vector(value);
    return rgb?.every(component=>component>=0 && component<=1) ? rgb : undefined;
};

function entries(document:ReaderDocument,raw:ReaderObject) {
    const dictionary=pdfStructureResolvedDict(document,raw);
    const get=(key:string)=>pdfStructureResolvedValue(document,dictionary?.entries[key]);
    const list=(key:string,maxEntries:number)=>pdfStructureResolvedArray(document,dictionary?.entries[key])
        .slice(0,maxEntries).map(value=>pdfStructureResolvedValue(document,value));
    return {dictionary,get,list,number:(key:string)=>pdfNumericValue(get(key)) ?? undefined,
        name:(key:string)=>pdfNameValue(get(key)),text:(key:string)=>pdfStructureStringValue(get(key)),
        vector:(key:string)=>vector(list(key,4)),ref:(key:string)=>reference(dictionary?.entries[key])};
}

export function pdfModelCuts(document:ReaderDocument,value:ReaderObject,defaultIntersection:boolean):ModelCut[]|undefined {
    const source=pdfStructureResolvedArray(document,value);
    if (!source.length) return undefined;
    return source.slice(0,16).flatMap<ModelCut>(raw=>{
        const cut=entries(document,raw);
        const orientation=cut.list('O',4);
        const [x,y,z]=orientation;
        const angle=(n:ReaderObject):n is number|null=>n===null || typeof n==='number' && Number.isFinite(n);
        if (!angle(x) || !angle(y) || !angle(z)) return [];
        if (orientation.length!==3 || orientation.filter(angle=>angle===null).length!==1
            || !orientation.every(angle=>angle===null || Number.isFinite(angle))) return [];
        const rgb=(key:string,fallback:Vector3)=>{
            const [colorSpace,...channels]=cut.list(key,5);
            return (pdfNameValue(colorSpace)==='DeviceRGB' && componentColor(channels)) || fallback;
        };
        const opacity=cut.number('PO');
        return [{center:cut.vector('C')??[0,0,0],orientation:[x,y,z],
            planeVisible:cut.get('PV')!==false,planeOpacity:opacity!==undefined && opacity>=0 && opacity<=1 ? opacity : 0.5,
            planeColor:rgb('PC',[1,1,1]),intersectionVisible:typeof cut.get('IV')==='boolean' ? cut.get('IV')===true : defaultIntersection,
            intersectionColor:usesPdfMember('crossSection','IC',cut.get)?rgb('IC',[0,1,0]):[0,1,0],showClipped:defaultIntersection && cut.get('ST')===true,
            capSection:defaultIntersection && cut.get('SC')===true}];
    });
}

export function pdfModelRenderMode(document:ReaderDocument,value:ReaderObject):ModelRenderMode|undefined {
    const source=entries(document,value);
    const type=source.name('Subtype');
    if (!type) return undefined;
    const rgb=(key:string)=>{
        const [space,...color]=source.list(key,5);
        return pdfNameValue(space)==='DeviceRGB' ? componentColor(color) : undefined;
    };
    const opacity=source.number('O'), crease=source.number('CV');
    return compact({type,...optionalField('edgeColor', usesPdfMember('renderMode','AC',source.get)?rgb('AC'):undefined),...optionalField('faceColor', rgb('FC')),
        ...(opacity!==undefined && opacity>=0 && opacity<=1 ? { opacity: opacity } : {}),
        ...(crease!==undefined && crease>=0 && crease<=180 ? { crease: crease } : {})});
}

export function pdfModelMeasures(document:ReaderDocument,value:ReaderObject):ModelMeasure[]|undefined {
    const source=pdfStructureResolvedArray(document,value);
    if (!source.length) return undefined;
    return source.slice(0,128).flatMap<ModelMeasure>(raw=>{
        const entry=entries(document,raw);
        const type=entry.name('Subtype');
        const anchor1=entry.vector('A1'), anchor2=entry.vector('A2'), textPosition=entry.vector('TP');
        if (!type || !['LD3','PD3','AD3','RD3','3DC'].includes(type) || !anchor1 || !textPosition || type!=='3DC' && !anchor2) return [];
        const precision=entry.number('P'), size=entry.number('TS'), extension=entry.number('EL');
        return [compact<ModelMeasure>({type,...optionalField('objectRef', reference(raw) ?? undefined),...optionalField('label', entry.text('TRL')),anchor1,...(anchor2 !== undefined && { anchor2 }),...optionalField('anchor3', entry.vector('A3')),...optionalField('anchor4', entry.vector('A4')),
            ...optionalField('anchorNormal', entry.vector('AP')),...optionalField('direction1', entry.vector('D1')),...optionalField('direction2', entry.vector('D2')),
            ...optionalField('node1', entry.text('N1')),...optionalField('node2', entry.text('N2')),textPosition,...optionalField('textX', entry.vector('TX')),...optionalField('textY', entry.vector('TY')),
            textSize:size!==undefined && size>0 ? Math.min(size,144) : 12,color:componentColor(entry.list('C',4))??[1,1,1],
            ...optionalField('value', entry.number('V')),...optionalField('units', entry.text('U')),precision:precision!==undefined && Number.isSafeInteger(precision) && precision>=0
                ? Math.min(precision,12) : 3,...optionalField('suffix', entry.text('UT')),extensionLength:extension!==undefined && extension>=0 ? Math.min(extension,8192) : 60,
            degrees:entry.get('DR')!==false,radius:entry.get('R')!==false,showCircle:entry.get('SC')===true,...optionalField('projectionRef', entry.ref('S') ?? undefined)})];
    });
}

export function pdfModelUnits(document:ReaderDocument,raw:ReaderObject) {
    const source=entries(document,raw);
    if (!source.dictionary) return undefined;
    const scale=(numeratorKey:string,denominatorKey:string,unitKey:string)=>{
        const explicitNumerator=source.number(numeratorKey),explicitDenominator=source.number(denominatorKey);
        const unit=source.text(unitKey);
        if (explicitNumerator===undefined && explicitDenominator===undefined && unit===undefined) return undefined;
        const numerator=explicitNumerator??1,denominator=explicitDenominator??1;
        return compact({numerator,denominator,unit,factor:denominator!==0 ? numerator/denominator : undefined});
    };
    return compact({creation:scale('TSm','TSn','TU'),user:scale('USm','USn','UU'),display:scale('DSm','DSn','DU')});
}

export function pdfModelGeospatial(document:ReaderDocument,raw:ReaderObject) {
    const source=entries(document,raw);
    if (source.name('Subtype')!=='GEO') return undefined;
    const system=(value:ReaderObject)=>{
        const entry=entries(document,value);
        const type=entry.name('Type');
        return type ? compact({type,epsg:entry.number('EPSG'),wkt:entry.text('WKT')}) : undefined;
    };
    const gcs=system(source.get('GCS'));
    const world=source.list('LPTS',12289), coordinates=source.list('GPTS',12289);
    if (!gcs || world.length!==coordinates.length || world.length<9 || world.length%3!==0
        || !numbers(world) || !numbers(coordinates)) return undefined;
    const matrix=pdfNumberArray(source.get('PCSM'));
    const projectedMatrix=gcs.type==='PROJCS' && matrix?.length===12 && matrix.every(Number.isFinite) ? matrix : undefined;
    return compact({coordinateSystem:gcs,displaySystem:system(source.get('DCS')),displayUnits:source.list('PDU',4).map(pdfNameValue).filter(Boolean),
        controlPoints:world.filter((_,index)=>index%3===0).map((_,index)=>{
            const from=index*3;
            return {world:vector(world.slice(from,from+3)),coordinate:vector(coordinates.slice(from,from+3))};
        }),projectedMatrix});
}

function modelMarkupTarget(document:ReaderDocument,source:ReturnType<typeof entries>,page?:{dict:{entries:{Annots?:ReaderObject}}}) {
    const name=source.text('3DA');
    const anchor=name===undefined || name===null ? source.get('3DA')
        : pdfStructureResolvedArray(document,page?.dict.entries.Annots)
            .map(ref=>entries(document,ref)).find(item=>item.text('NM')===name && item.name('Subtype')==='3D')?.dictionary;
    const annotation=entries(document,anchor);
    if (annotation.name('Subtype')!=='3D') return undefined;
    const artwork=annotation.get('3DD');
    const actualArtwork=isPdfStream(artwork) ? artwork : entries(document,artwork).get('3DD');
    const viewSource=entries(document,actualArtwork);
    const views=viewSource.list('VA',128);
    const select=(value:ReaderObject,depth=0):ReaderObject=>{
        if (pdfStructureResolvedDict(document,value)) return value;
        if (value===0 || typeof value==='number' && Number.isSafeInteger(value)) return views[value];
        const viewName=pdfNameValue(value);
        if (viewName==='F') return views[0];
        if (viewName==='L') return views.at(-1);
        if (viewName==='D' && depth===0) return select(viewSource.get('DV'),1);
        const alias=pdfStructureStringValue(value);
        return alias ? views.find(view=>entries(document,view).text('IN')===alias) : undefined;
    };
    const selected=select(annotation.get('3DV')) ?? select(viewSource.get('DV')) ?? views[0];
    return {artwork:actualArtwork,selected};
}

export function pdfModelMarkupIsVisible(document:ReaderDocument,raw:ReaderObject,page?:import('@mokrew/document/pdf/syntax/pdfValues').ParsedPdfPage) {
    const source=entries(document,raw);
    if (source.name('Subtype')!=='Markup3D') return true;
    const target=modelMarkupTarget(document,source,page);
    return !!target?.selected && target.selected===source.get('3DV');
}

export function pdfModelExternalMarkup(document:ReaderDocument,raw:ReaderObject,page?:import('@mokrew/document/pdf/syntax/pdfValues').ParsedPdfPage | undefined) {
    const source=entries(document,raw);
    if (source.name('Subtype')!=='Markup3D') return undefined;
    const view=source.get('3DV');
    const expectedHash=source.get('MD5');
    const annotationRef=source.ref('3DA');
    const target=modelMarkupTarget(document,source,page);
    let modelMatches:boolean|undefined;
    if (typeof expectedHash==='string' && expectedHash.length===16) {
        const stream=target?.artwork;
        if (isPdfStream(stream) && stream.data.length<=12*1024*1024) {
            try {
                const bytes=decodePdfStreamData(stream.data,stream.dict,{limits:{maxDecodedBytes:12*1024*1024}});
                modelMatches=createHash('md5').update(bytes).digest().toString('latin1')===expectedHash;
            } catch { /* Inaccessible model keeps the authored association without reporting a match. */ }
        }
    }
    return compact({annotationRef,annotationName:source.text('3DA'),viewRef:source.ref('3DV'),
        viewName:entries(document,view).text('XN'),visibleInInitialView:!!target?.selected && target.selected===view,modelMatches});
}
